-- USE [admfin_qualidados_prod]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

/*
------------------------------------------------------------------------------------------------------
	DATA:		02/12/2021
	VERSÃO:		1.01
	AUTOR: 		Paulo Sérgio Garcia
	EXEMPLOs: 	EXEC sp_sel_orcadoXrealizadoXtendenciaGerOfiCons  '1.2,3;4', '21.24;25', '1000019,1000035;1100055', '2021-10-01', 'A'
				EXEC sp_sel_orcadoXrealizadoXtendenciaGerOfiCons
					 @lista_empr = '1,2,3',
					 @lista_pldi = '21.24.25',
					 @lista_cere = '1000019;1000035;1100055',
					 @mesAnoCompetencia = '01/10/2021',
					 @opcao = 'A'

	Obs.: 
		Atenção ao formato de entrada da data, pode haver diferenças dependendo da configuração de
	    idioma do SQL Server (Ver também SET LANGUAGE, SET DATEFORMAT).

		Utilização da cláusula COLLATE DATABASE_DEFAULT nas comparações entre dados do banco 
		"admin_qualidados_prod" e do banco "tempdb" (tabelas temporárias), para evitar problemas 
		de conflito com a configuração de ORDENAÇÃO (Ver COLLATION).
		
		Os itens das listas (parâmetros) podem ser separados por ".", "," ou ";"
		
	Versão 1.00 - 	06/12/2021
		Revisão e limpeza do código, liberação para homologação e produção
					
	Versão 1.01 - 	10/12/2021
		Alteração na ordem das colunas Gerencial / Oficial na saída do SQL, conforme solicitação do
		Cliente
					
------------------------------------------------------------------------------------------------------
*/

CREATE OR ALTER PROCEDURE [dbo].[sp_sel_orcadoXrealizadoXtendenciaGerOfiCons]
(
	@lista_empr 		VARCHAR(8000),	-- Lista de códigos da Empresa, separados por ".", "," ou ";"
	@lista_pldi			VARCHAR(8000),	-- Lista de códigos de Planos Alternativos, separados por ".", "," ou ";"
	@lista_cere 		VARCHAR(8000),	-- Lista de códigos estruturados sem máscara de Centros de Resultado/Custo, separados por ".", "," ou ";"
	@mesAnoCompetencia	DATE,			-- Mês/Ano final do período a emitir (inicial sempre será 01/Ano)
	@opcao				VARCHAR(1)		-- Opção de seleção de contas: (G)erencial, (O)ficial ou (A)mbas
)

AS
BEGIN

	SET NOCOUNT ON

	--
	-- Valida parâmetros de chamada da stored procedure, gerando mensagem de erro
	-----------------------------------------------------------------------------------------------
	IF  (
			@lista_empr = '' 				OR 
			@lista_empr IS NULL				OR
			@lista_pldi = '' 				OR 
			@lista_pldi IS NULL				OR
			@lista_cere = '' 				OR
			@lista_cere IS NULL 			OR
			@opcao NOT IN ('A', 'G', 'O')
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
			@colPrevGer			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores orçados/previstos gerenciais p/mês
			@colPrevOfi			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores orçados/previstos oficiais p/mês
			@colPrevTot			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores orçados/previstos p/mês
			@colRealGer			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores realizados gerenciais p/mês
			@colRealOfi			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores realizados oficiais p/mês
			@colRealTot			VARCHAR(30),	-- Variável usada para montar nome de colunas de valores realizados
			@colTendGer 		VARCHAR(30),	-- Variável usada para montar nome de colunas de tendência calculadas gerenciais p/mês
			@colTendOfi 		VARCHAR(30),	-- Variável usada para montar nome de colunas de tendência calculadas oficiais p/mês
			@colTendTot			VARCHAR(30),	-- Variável usada para montar nome de colunas de tendência calculadas
			@colDiff	 		VARCHAR(30),	-- Variável usada para montar nome de colunas de diferenças calculadas
			@mes 				INT,			-- Contador de colunas/meses utilizados em WHILE
			@codEstruturado		VARCHAR(20),	-- Variável usada na rotina de cálculo/fórmula das linhas com contas sintéticas
			@lastresult			VARCHAR(20),	-- 			"
			@operador			VARCHAR(10),	-- 			"
			@numero				FLOAT,			-- 			"
			@pldiCodigo			INT,			-- Variável auxiliar para uso em CURSOR
			@resultado			VARCHAR(20),	-- Conta que receberá o resultado do cálculo (cursor)
			@ordem				INT,			-- Sequencia no cálculo/fórmula (tratamento do argumento no cursor)
			@argumento			VARCHAR(20),	-- Parcelas (contas ou valores) ou operadores ( + | - | * | / )
			@sql 				VARCHAR(MAX),	-- Script SQL dinâmico,
			@numeroRevisao		INT				-- Número da maior revisão do 1º mês do ano (será considerada para a coluna de orçamento)
			

	SET @mesCompetencia 		= DATEPART(MONTH, @mesAnoCompetencia)
	SET @anoCompetencia 		= DATEPART(YEAR, @mesAnoCompetencia)
	SET @dataInicialAno 		= DATEFROMPARTS(@anoCompetencia, 1, 1)
	SET @dataFinal				= EOMONTH(@mesAnoCompetencia)
	SET @dataFinalAno   		= DATEFROMPARTS(@anoCompetencia, 12, 31)
	SET @lastresult 	 		= ''
	SET @codEstruturado 		= ''
	SET @operador   	 		= ''
	SET @numero			 		= 0.00
	SET @numeroRevisao			= (
									SELECT	MAX(orca_nr_Revisao)
									FROM	Orcamento
									WHERE	orca_nr_Ano = @anoCompetencia
									  AND	orca_nr_Mes = 1 
								  )

	--
	-- Declaração e Criação de tabelas temporárias e variáveis:
	--
	-- Declaração  e inicialização de Tabelas variáveis para tratamento dos parâmetros (listas)
	-----------------------------------------------------------------------------------------------	

	--
	-- Lista de códigos de Empresas
	-----------------------------------------------------------------------------------------------	
	DECLARE	@table_empr		TABLE(Codigo INT NOT NULL)
	
	INSERT INTO @table_empr
		SELECT	CONVERT(INT, Items) 	As Codigo
		FROM	Split(REPLACE(REPLACE(@lista_empr, '.', ';'), ',', ';'), ';')

	--
	-- Lista de códigos de Planos Alternativos
	-----------------------------------------------------------------------------------------------	
	DECLARE	@table_pldi		TABLE(Codigo INT NOT NULL)

	INSERT INTO @table_pldi
		SELECT	CONVERT(INT, Items) 	As Codigo
		FROM	Split(REPLACE(REPLACE(@lista_pldi, '.', ';'), ',', ';'), ';')

	--
	-- Lista de códigos de Centros de Resultado/Custos
	-----------------------------------------------------------------------------------------------	
	DECLARE	@table_cere		TABLE(Codigo VARCHAR(20) NOT NULL)

	INSERT INTO @table_cere
		SELECT	Items 				As Codigo
		FROM	Split(REPLACE(REPLACE(@lista_cere, '.', ';'), ',', ';'), ';')
	
	--
	-- Declaração de tabela e CURSOR para tratamento dos cálculos com códigos de Planos 
	-- Alternativos para cálcular individualmente
	---------------------------------------------------------------------------------------
	DECLARE @table_formula	TABLE(
									Codigo 		INT 		NOT NULL,
									Resultado 	VARCHAR(20) NOT NULL, 
									Ordem 		INT			NOT NULL,
									Argumento 	VARCHAR(20) NOT NULL
								 )

	DECLARE db_pldi CURSOR FOR
		SELECT 	 Codigo
		FROM	 @table_pldi
		ORDER BY Codigo

	OPEN db_pldi

	FETCH NEXT FROM db_pldi INTO @pldiCodigo			-- Le o 1º registro da tabela

	WHILE @@FETCH_STATUS = 0
	BEGIN
	
		INSERT INTO @table_formula
			SELECT 
				@pldiCodigo 	As Codigo, 
				Resultado,
				Ordem, 
				Argumento
			FROM
				fcn_get_formula(@pldiCodigo)
			ORDER BY
				Resultado,
				Ordem

		FETCH NEXT FROM db_pldi INTO @pldiCodigo		-- Le o próximo registro do cursor

	END
	
	CLOSE db_pldi

	DEALLOCATE db_pldi

	--
	-- Declaração de CURSOR para tratar os cálculos a partir das fórmulas para as contas
	-- sintéticas, utilizando a função fcn_get_formula()
	---------------------------------------------------------------------------------------
	DECLARE db_formula CURSOR FOR
		SELECT 	
			Codigo,
			Resultado,
			Ordem, 
			Argumento
		FROM
			@table_formula
		ORDER BY
			Codigo,
			Resultado,
			Ordem

	--
	-- #TAB_TMP_01: para armazenar os dados de orçamento previsto e realizado lançados em contas
	-- analiticas do plano alternativa, será a origem dos dados para as outras operações
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #TAB_TMP_01
	(
		Tipo 					VARCHAR(30) 	NULL,
		EmprCodigo				INT				NULL,
		PldiCodigo				INT				NULL,
		CodigoEstrutSM			VARCHAR(20) 	NULL,
		Ano						INT				NULL,
		Mes						INT				NULL,
		Valor 					FLOAT 			NULL
	)

	--
	-- #TAB_TMP_02: para armazenar os dados calculados e acumulados em contas de níveis superiores
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #TAB_TMP_02
	(
		Tipo 					VARCHAR(30) 	NULL,
		empr_cd_empresa			INT				NULL,
		pldi_cd_codigo			INT				NULL,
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
		Tipo 					VARCHAR(30) 	NULL,
		empr_cd_empresa			INT				NULL,
		pldi_cd_codigo			INT				NULL,
		itpd_cd_estruturado 	VARCHAR(20) 	NULL,
		itpd_cd_ultnivel 		INT				NULL,
		itpd_tx_descricao 		VARCHAR(50) 	NULL,
		itpd_cd_estrutSM 		VARCHAR(20) 	NULL,
		itpd_tx_tipo 			VARCHAR(1) 		NULL,
		Valor 					FLOAT 			NULL
	)

	--
	-- Inicia a coleta dos dados nas VIEWS
	-----------------------------------------------------------------------------------------------

	--
	-- Preenche a tabela temporária #TAB_TMP_01 com os dados coletados na tabela ItensPDiversosSaldo
	-- e nas views ConsORCOrcamentoPA (previsto) e ConsORCLancamentoPA (realizado),
	-- conforme parâmetros na chamada da procedure
	--
	-- VLR_SLD_XXX_ANT		- origem das colunas de saldo do ano anterior (Gerencial, Oficial e Total)
	-- VLR_ORC_XXX_MYY		- origem das colunas mensais do valor orçado mensal (Gerencial, Oficial e Total)
	-- VLR_ORC_XXX_ACU 		- origem da coluna de valor orçado acumulado (Gerencial, Oficial e Total)
	-- VLR_REL_XXX_MYY		- origem das colunas mensais do valor realizado mensal (Gerencial, Oficial e Total)
	-- VLR_REL_XXX_ACU 		- origem da coluna de valor realizado acumulado (Gerencial, Oficial e Total)
	-- VLR_TND_XXX_MYY		- origem das colunas mensais de tendência mensal (Gerencial, Oficial e Total)
	-- VLR_TND_XXX_ACU 		- origem das colunas acumulado de tendência (Gerencial, Oficial e Total)
	-- VLR_TND_XXX_FUT 		- origem da coluna de valor tendência acumulado próximos anos (Gerencial, Oficial e Total)
	-----------------------------------------------------------------------------------------------
	
	--
	-- Valores Gerenciais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao IN ('A', 'G'))
	BEGIN
	
		INSERT INTO #TAB_TMP_01
			--
			-- Seleciona valores de saldo anterior Gerencial, apurados na tabela de 
			-- saldos dos planos alternativos (ItensPDiversosSaldo)
			---------------------------------------------------------------------------------------
			SELECT	
				'VLR_SLD_GER_ANT' 													AS Tipo,
				CERE.empr_cd_Empresa												AS EmprCodigo,
				PLDS.pldi_cd_codigo													AS PldiCodigo,
				ITPD.itpd_cd_EstrutSM												AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(IPDS.ipds_vl_SaldoGerencial, 0)								AS Valor
			FROM
				ItensPDiversosSaldo	IPDS
				JOIN
				ItensPDiversos		ITPD  ON  ITPD.itpd_cd_item = IPDS.itpd_cd_item
				JOIN
				PlanosDiversosSaldo	PLDS  ON  PLDS.plds_cd_pldSaldo = IPDS.plds_cd_pldSaldo
				LEFT OUTER JOIN
				CentroResultados	CERE  ON  CERE.cere_cd_Pcr = PLDS.cere_cd_Pcr
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = CERE.empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = PLDS.pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CERE.cere_cd_EstrutSM	COLLATE DATABASE_DEFAULT
			WHERE
				PLDS.plds_nr_ano = @anoCompetencia - 1
			--
			UNION ALL
			--
			-- Seleciona valores de Orçamento (previsto) Gerencial, até o mês/ano de competência,
			-- agrupados por conta do plano alternativo, ano e mês, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT
				'VLR_ORC_GER_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2)		AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND
				plco_tx_GerencialOficial = 'G'
			GROUP BY 
				empr_cd_Empresa, 
				pldi_cd_codigo, 
				itpd_cd_EstrutSM, 
				orca_nr_ano, 
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Orçamento (previsto) Gerencial, acumulados até o mês/ano de
			-- competência, agrupados por conta do plano alternativo, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT
				'VLR_ORC_GER_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN 
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'G'
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Gerenciais (Crédito - Débito),
			-- até o mês/ano de competência, agrupados por conta do plano alternativo, ano e mês, 
			-- apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_GER_M' + 
				RIGHT('00' + CAST(DATEPART(MONTH, lanc_dt_data) AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				DATEPART(YEAR, lanc_dt_data)										AS Ano,
				DATEPART(MONTH, lanc_dt_data)										AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE 
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'G'			  
			GROUP BY
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				DATEPART(YEAR, lanc_dt_data), 
				DATEPART(MONTH, lanc_dt_data)
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Gerenciais (Crédito - Débito),
			-- acumulados até o mês/ano de competência, agrupados por conta do plano alternativo,
			-- ano e mês, apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_GER_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'G'			  
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Gerencial, até o mês/ano de
			-- competência, agrupados por conta do plano alternativo, ano e mês, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_GER_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'G'			  
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				orca_nr_ano, 
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Gerencial, acumulados até o
			-- mês/ano de competência, agrupados por conta do plano alternativo, apurados na view
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_GER_ACU'													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'G'			  
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto para os próximos anos, última revisão)
			-- Gerencial, agrupados por conta do plano alternativo, apurados na view ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_GER_FUT' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) > @dataFinalAno
			  AND 
				plco_tx_GerencialOficial = 'G'			  
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo, 
				itpd_cd_EstrutSM
			--

	END
	
	--
	-- Valores Oficiais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao IN ('A', 'O'))
	BEGIN

		INSERT INTO #TAB_TMP_01
			--
			-- Seleciona valores de saldo anterior Oficial, apurados na tabela de 
			-- saldos dos planos alternativos (ItensPDiversosSaldo)
			-----------------------------------------------------------------------------------		
			SELECT	
				'VLR_SLD_OFI_ANT' 													AS Tipo,
				CERE.empr_cd_Empresa												AS EmprCodigo,
				PLDS.pldi_cd_codigo													AS PldiCodigo,
				ITPD.itpd_cd_EstrutSM												AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(IPDS.ipds_vl_SaldoOficial, 0)								AS Valor
			FROM
				ItensPDiversosSaldo	IPDS
				JOIN
				ItensPDiversos		ITPD  ON  ITPD.itpd_cd_item = IPDS.itpd_cd_item
				JOIN
				PlanosDiversosSaldo	PLDS  ON  PLDS.plds_cd_pldSaldo = IPDS.plds_cd_pldSaldo
				LEFT OUTER JOIN
				CentroResultados	CERE  ON  CERE.cere_cd_Pcr = PLDS.cere_cd_Pcr
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = CERE.empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = PLDS.pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CERE.cere_cd_EstrutSM	COLLATE DATABASE_DEFAULT
			WHERE
				PLDS.plds_nr_ano = @anoCompetencia - 1
			--
			UNION ALL
			--
			-- Seleciona valores de Orçamento (previsto) Oficial, até o mês/ano de competência,
			-- agrupados por conta do plano alternativo, ano e mês, apurados na view
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT
				'VLR_ORC_OFI_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2)		AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN 
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'
			GROUP BY 
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM,
				orca_nr_ano, 
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Orçamento (previsto) Oficial, acumulados até o mês/ano de
			-- competência, agrupados por conta do plano alternativo, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_ORC_OFI_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'
			GROUP BY 
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Oficiais (Crédito - Débito),
			-- até o mês/ano de competência, agrupados por conta do plano alternativo, ano e mês, 
			-- apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_OFI_M' + 
				RIGHT('00' + CAST(DATEPART(MONTH, lanc_dt_data) AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				DATEPART(YEAR, lanc_dt_data)										AS Ano,
				DATEPART(MONTH, lanc_dt_data)										AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE 
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'			  
			GROUP BY
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				DATEPART(YEAR, lanc_dt_data), 
				DATEPART(MONTH, lanc_dt_data)
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Oficiais (Crédito - Débito),
			-- acumulados até o mês/ano de competência, agrupados por conta do plano alternativo,
			-- ano e mês, apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_OFI_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'			  
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Gerencial, até o mês/ano de
			-- competência, agrupados por conta do plano alternativo, ano e mês, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_OFI_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'			  
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				orca_nr_ano, 
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Oficial, acumulados até o
			-- mês/ano de competência, agrupados por conta do plano alternativo, apurados na view
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_OFI_ACU'													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			  AND 
				plco_tx_GerencialOficial = 'O'			  
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto para os próximos anos, última revisão)
			-- Oficial, agrupados por conta do plano alternativo, apurados na view ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_OFI_FUT' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) > @dataFinalAno
			  AND 
				plco_tx_GerencialOficial = 'O'			  
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo, 
				itpd_cd_EstrutSM
			--

	END
	
	--
	-- Valores Gerenciais e Oficiais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao = 'A')
	BEGIN

		INSERT INTO #TAB_TMP_01
			--
			-- Seleciona o somatório dos valores de saldo anterior Oficial e Gerencial, apurados
			-- na tabela de saldos dos planos alternativos (ItensPDiversosSaldo)
			-----------------------------------------------------------------------------------		
			SELECT	
				'VLR_SLD_TOT_ANT' 													AS Tipo,
				CERE.empr_cd_Empresa												AS EmprCodigo,
				PLDS.pldi_cd_codigo													AS PldiCodigo,
				ITPD.itpd_cd_EstrutSM												AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(IPDS.ipds_vl_SaldoGerencial, 0) +
				ISNULL(IPDS.ipds_vl_SaldoOficial, 0)								AS Valor
			FROM
				ItensPDiversosSaldo	IPDS
				JOIN
				ItensPDiversos		ITPD  ON  ITPD.itpd_cd_item = IPDS.itpd_cd_item
				JOIN
				PlanosDiversosSaldo	PLDS  ON  PLDS.plds_cd_pldSaldo = IPDS.plds_cd_pldSaldo
				LEFT OUTER JOIN
				CentroResultados	CERE  ON  CERE.cere_cd_Pcr = PLDS.cere_cd_Pcr
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = CERE.empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = PLDS.pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CERE.cere_cd_EstrutSM	COLLATE DATABASE_DEFAULT
			WHERE
				PLDS.plds_nr_ano = @anoCompetencia - 1
			--
			UNION ALL
			--
			-- Seleciona o somatório dos valores de Orçamento (previsto) Gerencial e Oficial, do ano
			-- inteiro, agrupados por conta do plano alternativo, ano e mês, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT
				'VLR_ORC_TOT_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2)		AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo, 
				itpd_cd_EstrutSM,
				orca_nr_ano,
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Orçamento (previsto) Gerencial e Oficial, acumulados até o final
			-- do ano de competência, agrupados por conta do plano alternativo, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_ORC_TOT_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_nr_Revisao = @numeroRevisao
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY 
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Gerenciais e Oficiais (Crédito
			-- - Débito), até mês/ano de competência, agrupados por conta do plano alternativo, ano
			-- e mês, apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_TOT_M' + 
				RIGHT('00' + CAST(DATEPART(MONTH, lanc_dt_data) AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				DATEPART(YEAR, lanc_dt_data)										AS Ano,
				DATEPART(MONTH, lanc_dt_data)										AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE 
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY
				empr_cd_Empresa, 
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				DATEPART(YEAR, lanc_dt_data), 
				DATEPART(MONTH, lanc_dt_data)
			--
			UNION ALL
			--
			-- Seleciona valores Realizados dos lançamentos contábeis Gerenciais e Oficiais (Crédito
			-- - Débito), acumulados até o final do ano de competência, agrupados por conta do plano
			-- alternativo, ano e mês, apurados na view ConsORCLancamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_REL_TOT_ACU' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(Credito) - SUM(Debito), 0)								AS Valor
			FROM
				ConsORCLancamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = CodPCREstSMCredito		COLLATE DATABASE_DEFAULT
			WHERE
				(natu_cd_natureza = 3
			   OR
				natu_cd_natureza = 4)
			  AND
				lanc_dt_data BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Gerencial e Oficial, do ano
			-- inteiro, agrupados por conta do plano alternativo, ano e mês, apurados na view 
			-- ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_TOT_M' + RIGHT('00' + CAST(orca_nr_mes AS VARCHAR), 2) 	AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				orca_nr_ano															AS Ano,
				orca_nr_mes															AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM, 
				orca_nr_ano, 
				orca_nr_mes
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto última revisão) Gerencial e Oficial, 
			-- acumulados até o mês/ano de competência, agrupados por conta do plano alternativo,
			-- apurados na view ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_TOT_ACU'													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) BETWEEN @dataInicialAno AND @dataFinal
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo,
				itpd_cd_EstrutSM
			--
			UNION ALL
			--
			-- Seleciona valores de Tendência (previsto para os próximos anos, última revisão)
			-- Oficial, agrupados por conta do plano alternativo, apurados na view ConsORCOrcamentoPA 
			---------------------------------------------------------------------------------------
			SELECT 	
				'VLR_TND_TOT_FUT' 													AS Tipo,
				empr_cd_Empresa														AS EmprCodigo,
				pldi_cd_codigo														AS PldiCodigo,
				itpd_cd_EstrutSM													AS CodigoEstrutSM,
				NULL																AS Ano,
				NULL																AS Mes,
				ISNULL(SUM(VALOR), 0) 												AS Valor
			FROM  	
				ConsORCOrcamentoPA
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = empr_cd_Empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = pldi_cd_codigo
				JOIN
				@table_cere			TV3	  ON  TV3.Codigo = cere_cd_EstrutSM			COLLATE DATABASE_DEFAULT
			WHERE 
				orca_tx_UltRevisao = 'S'
			  AND 
				DATEFROMPARTS(orca_nr_ano, orca_nr_mes, 1) > @dataFinalAno
			GROUP BY 
				empr_cd_Empresa,
				pldi_cd_codigo, 
				itpd_cd_EstrutSM
			--
			
	END
	
	--
	-- Inicia o acumulo dos dados coletados (#TAB_TMP_01) em #TAB_TMP_02
	--
	-- Preenche a tabela temporária #TAB_TMP_02 com o somatório dos dados da primeira tabela, criando
	-- as futuras colunas (defindas por Tipo), com oo somatório dos valores para extração posterior
	-- (acumula em níveis superiores). Percentuais serão calculados posteriormente.
	-----------------------------------------------------------------------------------------------
	
	--
	-- Valores Gerenciais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao IN ('A', 'G'))
	BEGIN
	
		INSERT INTO #TAB_TMP_02
			--
			-- VLR_SLD_XXX_ANT (coluna de valor realizado acumulado no ano anterior)
			-- (A)
			-----------------------------------------------------------------------------------
			SELECT
				'VLR_SLD_GER_ANT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_SLD_GER_ANT'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				)	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_ORC_XXX_ACU (coluna de valor orçado acumulado no período)
			-- (B')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_ORC_GER_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_ORC_GER_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_REL_XXX_ACU (coluna de valor realizado acumulado no periodo)
			-- (B'')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_REL_GER_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_REL_GER_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_ACU (coluna de valor de Tendência acumulado no período
			-- (B''')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_GER_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_TND_GER_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_FUT (coluna de valor orçado para o próximo ano (Tendência))
			-- (C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_GER_FUT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE 	TIPO		= 'VLR_TND_GER_FUT'
					  AND 	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_ORC_XXX (coluna de TOTAL A + B' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_ORC_GER',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_GER_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_ORC_GER_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_GER_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_REL_XXX (coluna de TOTAL A + B'' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_REL_GER',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 			= 'VLR_SLD_GER_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 			= 'VLR_REL_GER_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 			= 'VLR_TND_GER_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_TND_XXX (coluna de TOTAL A + B''' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_TND_GER',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_GER_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_GER_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_GER_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--

		IF	(@opcao = 'G')
		BEGIN
		
			INSERT INTO #TAB_TMP_02
				--
				-- DIF_REL_ORC_ACU (coluna de diferença entre realizado e orçado acumulados no período)
				-----------------------------------------------------------------------------------
				SELECT
					'DIF_REL_ORC_ACU',
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					ISNULL((
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM   #TAB_TMP_01
							WHERE  TIPO 		= 'VLR_REL_GER_ACU'
							  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
							  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
							  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						   ) -
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM  #TAB_TMP_01
							WHERE  TIPO 		= 'VLR_ORC_GER_ACU'
							  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
							  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
							  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
							)), 0) AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--

		END

	END
	
	--
	-- Valores Oficiais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao IN ('A', 'O'))
	BEGIN

		INSERT INTO #TAB_TMP_02
			--
			-- VLR_SLD_XXX_ANT (coluna de valor realizado acumulado no ano anterior)
			-- (A)
			-----------------------------------------------------------------------------------
			SELECT
				'VLR_SLD_OFI_ANT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO 		= 'VLR_SLD_OFI_ANT'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				)	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_ORC_XXX_ACU (coluna de valor orçado acumulado no período)
			-- (B')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_ORC_OFI_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO 		= 'VLR_ORC_OFI_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_REL_XXX_ACU (coluna de valor realizado acumulado no periodo)
			-- (B'')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_REL_OFI_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_REL_OFI_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_ACU (coluna de valor de Tendência acumulado no período
			-- (B''')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_OFI_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_TND_OFI_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_FUT (coluna de valor orçado para o próximo ano (Tendência))
			-- (C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_OFI_FUT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO 		= 'VLR_TND_OFI_FUT'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_ORC_XXX (coluna de TOTAL A + B' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_ORC_OFI',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_OFI_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_ORC_OFI_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_OFI_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_REL_XXX (coluna de TOTAL A + B'' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_REL_OFI',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_OFI_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_REL_OFI_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_OFI_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_TND_XXX (coluna de TOTAL A + B''' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_TND_OFI',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_OFI_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_OFI_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_OFI_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--

		IF	(@opcao = 'O')
		BEGIN

			INSERT INTO #TAB_TMP_02
				--
				-- DIF_REL_ORC_ACU (coluna de diferença entre realizado e orçado acumulados no período)
				-----------------------------------------------------------------------------------
				SELECT
					'DIF_REL_ORC_ACU',
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					ISNULL((
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM   #TAB_TMP_01
							WHERE  TIPO 		= 'VLR_REL_OFI_ACU'
							  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
							  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
							  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						   ) -
						   (SELECT ISNULL(SUM(Valor), 0)
							FROM  #TAB_TMP_01
							WHERE  TIPO 		= 'VLR_ORC_OFI_ACU'
							  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
							  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
							  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
							)), 0) AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--

		END

	END
	
	--
	-- Valores Gerenciais e Oficiais
	-----------------------------------------------------------------------------------------------
	IF	(@opcao = 'A')
	BEGIN

		INSERT INTO #TAB_TMP_02
			--
			-- VLR_SLD_XXX_ANT (coluna de valor realizado acumulado no ano anterior)
			-- (A)
			-----------------------------------------------------------------------------------
			SELECT
				'VLR_SLD_TOT_ANT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_SLD_TOT_ANT'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				)	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_ORC_XXX_ACU (coluna de valor orçado acumulado no período)
			-- (B')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_ORC_TOT_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_ORC_TOT_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_REL_XXX_ACU (coluna de valor realizado acumulado no periodo)
			-- (B'')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_REL_TOT_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_REL_TOT_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_ACU (coluna de valor de Tendência acumulado no período
			-- (B''')
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_TOT_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_TND_TOT_ACU'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_TND_XXX_FUT (coluna de valor orçado para o próximo ano (Tendência))
			-- (C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_TND_TOT_FUT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				(
					SELECT	ISNULL(SUM(Valor), 0)
					FROM	#TAB_TMP_01
					WHERE	TIPO		= 'VLR_TND_TOT_FUT'
					  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
					  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
					  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
				) 	AS 	Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_ORC_XXX (coluna de TOTAL A + B' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_ORC_TOT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_TOT_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_ORC_TOT_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_TOT_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN 
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- VLR_SOM_REL_XXX (coluna de TOTAL A + B'' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_REL_TOT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_TOT_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_REL_TOT_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_TOT_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			--
			-- VLR_SOM_TND_XXX (coluna de TOTAL A + B''' + C)
			-----------------------------------------------------------------------------------
			SELECT	
				'VLR_SOM_TND_TOT',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_SLD_TOT_ANT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_TOT_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) +
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_TND_TOT_FUT'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM  	
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--
			UNION ALL
			--
			-- DIF_REL_ORC_ACU (coluna de diferença entre realizado e orçado acumulados no período)
			-----------------------------------------------------------------------------------
			SELECT
				'DIF_REL_ORC_ACU',
				PlanosDiversos.empr_cd_empresa,
				ItensPDiversos.pldi_cd_codigo,
				ItensPDiversos.itpd_cd_estruturado,
				ItensPDiversos.itpd_cd_ultnivel,
				ItensPDiversos.itpd_tx_descricao,
				ItensPDiversos.itpd_cd_estrutSM,
				ItensPDiversos.itpd_tx_tipo,
				ISNULL((
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM   #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_REL_TOT_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					   ) -
					   (SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE  TIPO 		= 'VLR_ORC_TOT_ACU'
						  AND  EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND  PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND  CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
						)), 0) AS Valor
			FROM
				ItensPDiversos
				LEFT OUTER JOIN
				PlanosDiversos 			  ON  ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo
				JOIN
				@table_empr			TV1	  ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
				JOIN
				@table_pldi			TV2	  ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
			--

	END

	--
	-- Loop para carregar colunas mensais de valores orçados, realizados, tendências e
	-- diferenças
	---------------------------------------------------------------------------------------
	SET @mes = 1

	WHILE @mes <= @mesCompetencia
	BEGIN

		SET @colPrevGer  = N'VLR_ORC_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colPrevOfi  = N'VLR_ORC_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colPrevTot  = N'VLR_ORC_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealGer  = N'VLR_REL_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealOfi  = N'VLR_REL_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealTot  = N'VLR_REL_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendGer  = N'VLR_TND_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendOfi  = N'VLR_TND_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendTot  = N'VLR_TND_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colDiff  	 = N'DIF_REL_ORC_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)

		--
		-- Valores Gerenciais
		-----------------------------------------------------------------------------------------------
		IF	(@opcao IN ('A', 'G'))
		BEGIN
		
			INSERT INTO #TAB_TMP_02
				--
				-- VLR_ORC_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colPrevGer,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colPrevGer
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_REAL_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colRealGer,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colRealGer
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_TND_XXX_MYY (colunas mensais de Tendência)
				-----------------------------------------------------------------------------------
				SELECT	
					@colTendGer,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO 			= @colTendGer
						  AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--

			IF	(@opcao = 'G')
			BEGIN
			
				INSERT INTO #TAB_TMP_02
					--
					-- DIF_REL_ORC_MYY (coluna de diferença entre realizado e orçado mensal no período)
					-----------------------------------------------------------------------------------
					SELECT	@colDiff,
							PlanosDiversos.empr_cd_empresa,
							ItensPDiversos.pldi_cd_codigo,
							itpd_cd_estruturado,
							itpd_cd_ultnivel,
							itpd_tx_descricao,
							itpd_cd_estrutSM,
							itpd_tx_tipo,
							ISNULL((
									(SELECT ISNULL(SUM(Valor), 0)
									 FROM  #TAB_TMP_01
									 WHERE TIPO 		= @colRealGer
									   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
									   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
									   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
									) -
									(SELECT ISNULL(SUM(Valor), 0)
									 FROM #TAB_TMP_01
									 WHERE TIPO 		= @colPrevGer
									   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
									   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
									   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
									)), 0)						AS Valor
					FROM  	
						ItensPDiversos
						LEFT OUTER JOIN
						PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
						JOIN
						@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
						JOIN
						@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
					--

			END

		END
		
		--
		-- Valores Oficiais
		-----------------------------------------------------------------------------------------------
		IF	(@opcao IN ('A', 'O'))
		BEGIN
		
			INSERT INTO #TAB_TMP_02
				--
				-- VLR_ORC_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colPrevOfi,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colPrevOfi
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_REAL_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colRealOfi,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colRealOfi
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_TND_XXX_MYY (colunas mensais de Tendência)
				-----------------------------------------------------------------------------------
				SELECT	
					@colTendOfi,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO 			= @colTendOfi
						  AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--

			IF	(@opcao = 'O')
			BEGIN
			
				INSERT INTO #TAB_TMP_02
					--
					-- DIF_REL_ORC_MYY (coluna de diferença entre realizado e orçado mensal no período)
					-----------------------------------------------------------------------------------
					SELECT	@colDiff,
							PlanosDiversos.empr_cd_empresa,
							ItensPDiversos.pldi_cd_codigo,
							ItensPDiversos.itpd_cd_estruturado,
							ItensPDiversos.itpd_cd_ultnivel,
							ItensPDiversos.itpd_tx_descricao,
							ItensPDiversos.itpd_cd_estrutSM,
							ItensPDiversos.itpd_tx_tipo,
							ISNULL((
									(SELECT ISNULL(SUM(Valor), 0)
									 FROM  #TAB_TMP_01
									 WHERE TIPO 		= @colRealOfi
									   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
									   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
									   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
									) -
									(SELECT ISNULL(SUM(Valor), 0)
									 FROM #TAB_TMP_01
									 WHERE TIPO 		= @colPrevOfi
									   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
									   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
									   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
									)), 0)						AS Valor
					FROM  	
						ItensPDiversos
						LEFT OUTER JOIN
						PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
						JOIN
						@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
						JOIN
						@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
					--

			END

		END
		
		--
		-- Valores Gerenciais e Oficiais
		-----------------------------------------------------------------------------------------------
		IF	(@opcao = 'A')
		BEGIN
		
			INSERT INTO #TAB_TMP_02
				--
				-- VLR_ORC_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colPrevTot,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colPrevTot
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_REAL_XXX_MYY (colunas mensais de valores orçados)
				-----------------------------------------------------------------------------------
				SELECT	
					@colRealTot,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT	ISNULL(SUM(Valor), 0)
						FROM	#TAB_TMP_01
						WHERE	TIPO 		= @colRealTot
						  AND	EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND	PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND	CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- VLR_TND_XXX_MYY (colunas mensais de Tendência)
				-----------------------------------------------------------------------------------
				SELECT	
					@colTendTot,
					PlanosDiversos.empr_cd_empresa,
					ItensPDiversos.pldi_cd_codigo,
					ItensPDiversos.itpd_cd_estruturado,
					ItensPDiversos.itpd_cd_ultnivel,
					ItensPDiversos.itpd_tx_descricao,
					ItensPDiversos.itpd_cd_estrutSM,
					ItensPDiversos.itpd_tx_tipo,
					(
						SELECT ISNULL(SUM(Valor), 0)
						FROM  #TAB_TMP_01
						WHERE TIPO 			= @colTendTot
						  AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
						  AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
						  AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
					) 	AS Valor
				FROM
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--
				UNION ALL
				--
				-- DIF_REL_ORC_MYY (coluna de diferença entre realizado e orçado mensal no período)
				-----------------------------------------------------------------------------------
				SELECT	@colDiff,
						PlanosDiversos.empr_cd_empresa,
						ItensPDiversos.pldi_cd_codigo,
						ItensPDiversos.itpd_cd_estruturado,
						ItensPDiversos.itpd_cd_ultnivel,
						ItensPDiversos.itpd_tx_descricao,
						ItensPDiversos.itpd_cd_estrutSM,
						ItensPDiversos.itpd_tx_tipo,
						ISNULL((
								(SELECT ISNULL(SUM(Valor), 0)
								 FROM  #TAB_TMP_01
								 WHERE TIPO 		= @colRealTot
								   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
								   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
								   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')  COLLATE DATABASE_DEFAULT
								) -
								(SELECT ISNULL(SUM(Valor), 0)
								 FROM #TAB_TMP_01
								 WHERE TIPO 		= @colPrevTot
								   AND EmprCodigo	= PlanosDiversos.empr_cd_empresa
								   AND PldiCodigo	= ItensPDiversos.pldi_cd_codigo
								   AND CodigoEstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') COLLATE DATABASE_DEFAULT
								)), 0)						AS Valor
				FROM  	
					ItensPDiversos
					LEFT OUTER JOIN
					PlanosDiversos			  ON  ItensPDiversos.pldi_cd_codigo 	= PlanosDiversos.pldi_cd_codigo
					JOIN
					@table_empr			TV1   ON  TV1.Codigo = PlanosDiversos.empr_cd_empresa
					JOIN
					@table_pldi			TV2   ON  TV2.Codigo = ItensPDiversos.pldi_cd_codigo
				--

		END	

		SET @mes = @mes + 1

	END

	--
	-- Abre o CURSOR para tratar os cálculos a partir das fórmulas inserida nas contas
	-- sintéticas do plano alternativo
	---------------------------------------------------------------------------------------
	OPEN db_formula

	FETCH NEXT FROM db_formula INTO @pldiCodigo, @resultado, @ordem, @argumento			-- Le o 1º registro da tabela

	WHILE @@FETCH_STATUS = 0
	BEGIN

		-- Identifica o conteúdo do argumento
		IF (SUBSTRING(@argumento, 1, 1) = '[')					-- Trata o argumento como uma conta
			SET @codEstruturado = SUBSTRING(@argumento, 2, LEN(@argumento) - 2)
		ELSE IF (SUBSTRING(@argumento, 1, 1) = '@')				-- Trata o argumento como número ou valor
			SET @numero = CAST(SUBSTRING(@argumento, 2, LEN(@argumento) - 1) AS FLOAT)
		ELSE													-- Trata o argumento como um operador
			SET @operador = SUBSTRING(@argumento, 1, 1)

		IF (@resultado <> @lastresult)
		BEGIN

			IF (@lastresult <> '')
			BEGIN

				-- Grava a atualização dos valores na tabela temporária #TAB_TMP_02
				UPDATE	TT2
				SET 	TT2.Valor = TT3.Valor
				FROM	#TAB_TMP_02				 	TT2
						JOIN #TAB_TMP_03	 		TT3
						ON  TT2.Tipo				= TT3.Tipo 			   		COLLATE DATABASE_DEFAULT
						AND TT2.empr_cd_empresa		= TT3.empr_cd_empresa
						AND TT2.pldi_cd_codigo		= TT3.pldi_cd_codigo
						AND TT2.itpd_cd_estruturado	= TT3.itpd_cd_estruturado 	COLLATE DATABASE_DEFAULT
				WHERE	TT2.itpd_cd_estruturado 	= @lastresult			    COLLATE DATABASE_DEFAULT

				TRUNCATE TABLE #TAB_TMP_03

			END

			-- Lê os dados da tabela #TAB_TMP_02 referente ao novo @resultado, inserindo na tabela #TAB_TMP_03 (trabalho)
			INSERT INTO #TAB_TMP_03
				SELECT *
				FROM  #TAB_TMP_02				TT2
				WHERE TT2.itpd_cd_estruturado	= @resultado 		COLLATE DATABASE_DEFAULT
				  AND TT2.pldi_cd_codigo		= @pldiCodigo

			SET @lastresult = @resultado

		END

		-- Processa o cálculo dos valores
		IF (@ordem = 1)							-- 1º Argumento, DEVE ser uma conta (linha)
		BEGIN

			-- Inicializa os valores na tabela temporária #TAB_TMP_03, a partir dos valores em #TAB_TMP_02 para a 1ª conta na fórmula
			UPDATE	TT3
			SET		TT3.Valor = TT2.Valor
			FROM  	#TAB_TMP_03				 	TT3
					JOIN #TAB_TMP_02			TT2
					ON 	TT3.Tipo				= TT2.Tipo			COLLATE DATABASE_DEFAULT
					AND TT3.empr_cd_empresa	 	= TT2.empr_cd_empresa
					AND TT3.pldi_cd_codigo      = TT2.pldi_cd_codigo
			WHERE TT3.pldi_cd_codigo      = @pldiCodigo
			  AND TT3.itpd_cd_estruturado = @resultado		 		COLLATE DATABASE_DEFAULT
			  AND TT2.itpd_cd_estruturado = @codEstruturado	 		COLLATE DATABASE_DEFAULT

		END
		ELSE IF (@ordem % 2 <> 0)			-- Demais argumentos podem ser contas (linha), operadores ou valor
		BEGIN								-- Argumentos impares são contas ou valores, enquanto que os pares são operadores (são armazenados para o próximo fetch do cursor)

			IF (@operador = '+')			-- SOMA
			BEGIN

				IF (@codEstruturado <> '')
				BEGIN

					-- Soma o conteúdo da linha em @codEstruturado com o conteúdo da linha em @resultado
					UPDATE	TT3
					SET		TT3.Valor = TT3.Valor + TT2.Valor
					FROM  	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON	TT3.Tipo 			= TT2.Tipo			 COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo  = TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		 COLLATE DATABASE_DEFAULT
					  AND TT2.itpd_cd_estruturado	= @codEstruturado	 COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Soma o conteúdo da linha em @codEstruturado com o valor em @numero (todas colunas)
					UPDATE 	TT3
					SET 	TT3.Valor = TT3.Valor + @numero
					FROM  	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo			= TT2.Tipo			COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo	= TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '-')		-- SUBTRAÇÃO
			BEGIN

				IF (@codEstruturado <> '')
				BEGIN

					-- Subtrai o conteúdo da linha em @codEstruturado, da linha em @resultado
					UPDATE	TT3
					SET 	TT3.Valor = TT3.Valor - TT2.Valor
					FROM  	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo 			= TT2.Tipo			COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo	= TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT
					  AND TT2.itpd_cd_estruturado	= @codEstruturado	COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Subtrai o valor em @numero do conteúdo da linha em @resultado (todas colunas)
					UPDATE 	TT3
					SET 	TT3.Valor = TT3.Valor - @numero
					FROM  	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo 			= TT2.Tipo			COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo	= TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '*')		-- MULTIPLICAÇÃO
			BEGIN

				IF (@codEstruturado <> '')
				BEGIN

					-- Multiplica o conteúdo da linha em @resultado, pelo conteúdo da linha em @codEstruturado
					UPDATE	TT3
					SET		TT3.Valor = TT3.Valor * TT2.Valor
					FROM	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo 				= TT2.Tipo		COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo  = TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT
					  AND TT2.itpd_cd_estruturado	= @codEstruturado	COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Multiplica o conteúdo da linha em @resultado, pelo valor em @numero (todas colunas)
					UPDATE	TT3
					SET		TT3.Valor = TT3.Valor * @numero
					FROM  	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo			= TT2.Tipo			COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo	= TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT

				END

			END
			ELSE  IF (@operador = '/')		-- DIVISÃO
			BEGIN

				IF (@codEstruturado <> '')
				BEGIN

					-- Divide o conteúdo da linha em @resultado, pelo conteúdo da linha em @codEstruturado
					UPDATE	TT3
					SET		TT3.Valor = TT3.Valor / TT2.Valor
					FROM	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON	TT3.Tipo 			= TT2.Tipo			 COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo  = TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		 COLLATE DATABASE_DEFAULT
					  AND TT2.itpd_cd_estruturado	= @codEstruturado	 COLLATE DATABASE_DEFAULT

				END
				ELSE
				BEGIN

					-- Divide o conteúdo da linha em @resultado, pelo valor em @numero (todas colunas)
					UPDATE	TT3
					SET		TT3.Valor = TT3.Valor / @numero
					FROM	#TAB_TMP_03				TT3
							JOIN #TAB_TMP_02		TT2
							ON  TT3.Tipo			= TT2.Tipo			COLLATE DATABASE_DEFAULT
							AND TT3.empr_cd_empresa	= TT2.empr_cd_empresa
							AND TT3.pldi_cd_codigo	= TT2.pldi_cd_codigo
					WHERE TT3.pldi_cd_codigo		= @pldiCodigo
					  AND TT3.itpd_cd_estruturado	= @resultado		COLLATE DATABASE_DEFAULT

				END

			END

		END

		-- Limpa variáveis utilizadas no cálculo
		SET @codEstruturado = ''
		SET @numero			 = 0.00

		FETCH NEXT FROM db_formula INTO @pldiCodigo, @resultado, @ordem, @argumento		-- Le o próximo registro do cursor

	END

	---- testa se houve atualização e grava o resultado da última operação em #TAB_TMP_02
	IF (@lastresult <> '')
	BEGIN

		-- Grava a atualização dos valores na tabela temporária #TAB_TMP_02
		UPDATE	TT2
		SET 	TT2.Valor = TT3.Valor
		FROM	#TAB_TMP_02				 	TT2
				JOIN #TAB_TMP_03	 		TT3
				ON  TT2.Tipo				= TT3.Tipo 			   		COLLATE DATABASE_DEFAULT
				AND TT2.empr_cd_empresa		= TT3.empr_cd_empresa
				AND TT2.pldi_cd_codigo		= TT3.pldi_cd_codigo
				AND TT2.itpd_cd_estruturado	= TT3.itpd_cd_estruturado 	COLLATE DATABASE_DEFAULT
		WHERE	TT2.itpd_cd_estruturado 	= @lastresult			    COLLATE DATABASE_DEFAULT

	END

	CLOSE db_formula

	DEALLOCATE db_formula
	
	--
	-- Extração da GRID, utilizando um Sum/Case dinâmico
	--
	-- Obs. A letra N, no inicio do comando é para identificar que o texto é Unicode, que
	-- permite até 8000 caracteres em uma varchar, caso contrário o limite é de 4000, o que
	-- pode dar erro na execução se o comando SQL for muito extenso
	---------------------------------------------------------------------------------------
	SET @sql = N'SELECT'
--			  + ' empr_cd_empresa AS EMPRESA,'
			  + ' itpd_cd_estruturado AS CONTA,'
--			  + ' itpd_cd_ultnivel AS NIVEL,'
			  + ' itpd_tx_descricao AS "DESCRIÇÃO",'
--			  + ' itpd_cd_estrutSM AS CONTASM,'
--			  + ' itpd_tx_tipo AS Tipo,'

	--
	-- Carrega as colunas de valores de Saldo Anterior, conforme o parâmetro @opção
	-----------------------------------------------------------------------------------		
	IF	(@opcao = 'A')
	BEGIN

		SET @sql = @sql +  ' SUM(CASE Tipo WHEN ''VLR_SLD_OFI_ANT'' THEN Valor END) AS VLR_SLD_OFI_ANT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SLD_GER_ANT'' THEN Valor END) AS VLR_SLD_GER_ANT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SLD_TOT_ANT'' THEN Valor END) AS VLR_SLD_TOT_ANT'

	END

	IF	(@opcao = 'G')
	BEGIN

		SET @sql = @sql + ' SUM(CASE Tipo WHEN ''VLR_SLD_GER_ANT'' THEN Valor END) AS VLR_SLD_GER_ANT'

	END

	IF	(@opcao = 'O')
	BEGIN

		SET @sql = @sql + ' SUM(CASE Tipo WHEN ''VLR_SLD_OFI_ANT'' THEN Valor END) AS VLR_SLD_OFI_ANT'

	END

	--
	-- Loop para carregar colunas de valores mensais, conforme o parâmetro @opção
	---------------------------------------------------------------------------------------
	SET @mes = 1

	WHILE @mes <= @mesCompetencia
	BEGIN

		SET @colPrevGer  = N'VLR_ORC_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colPrevOfi  = N'VLR_ORC_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colPrevTot  = N'VLR_ORC_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealGer  = N'VLR_REL_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealOfi  = N'VLR_REL_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colRealTot  = N'VLR_REL_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendGer  = N'VLR_TND_GER_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendOfi  = N'VLR_TND_OFI_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colTendTot  = N'VLR_TND_TOT_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)
		SET @colDiff  	 = N'DIF_REL_ORC_M' + RIGHT('00' + CAST(@mes AS VARCHAR), 2)

		IF	(@opcao = 'A')
		BEGIN

			SET @sql = @sql + ', SUM(CASE Tipo WHEN ''' + @colPrevOfi + ''' THEN Valor END) AS ' + @colPrevOfi
							+ ', SUM(CASE Tipo WHEN ''' + @colPrevGer + ''' THEN Valor END) AS ' + @colPrevGer
							+ ', SUM(CASE Tipo WHEN ''' + @colPrevTot + ''' THEN Valor END) AS ' + @colPrevTot
							+ ', SUM(CASE Tipo WHEN ''' + @colRealOfi + ''' THEN Valor END) AS ' + @colRealOfi
							+ ', SUM(CASE Tipo WHEN ''' + @colRealGer + ''' THEN Valor END) AS ' + @colRealGer
							+ ', SUM(CASE Tipo WHEN ''' + @colRealTot + ''' THEN Valor END) AS ' + @colRealTot
							+ ', SUM(CASE Tipo WHEN ''' + @colDiff    + ''' THEN Valor END) AS ' + @colDiff
							+ ', SUM(CASE Tipo WHEN ''' + @colTendOfi + ''' THEN Valor END) AS ' + @colTendOfi
							+ ', SUM(CASE Tipo WHEN ''' + @colTendGer + ''' THEN Valor END) AS ' + @colTendGer
							+ ', SUM(CASE Tipo WHEN ''' + @colTendTot + ''' THEN Valor END) AS ' + @colTendTot

		END

		IF	(@opcao = 'G')
		BEGIN

			SET @sql = @sql + ', SUM(CASE Tipo WHEN ''' + @colPrevGer + ''' THEN Valor END) AS ' + @colPrevGer
							+ ', SUM(CASE Tipo WHEN ''' + @colRealGer + ''' THEN Valor END) AS ' + @colRealGer
							+ ', SUM(CASE Tipo WHEN ''' + @colDiff    + ''' THEN Valor END) AS ' + @colDiff
							+ ', SUM(CASE Tipo WHEN ''' + @colTendGer + ''' THEN Valor END) AS ' + @colTendGer

		END

		IF	(@opcao = 'O')
		BEGIN

			SET @sql = @sql + ', SUM(CASE Tipo WHEN ''' + @colPrevOfi + ''' THEN Valor END) AS ' + @colPrevOfi
							+ ', SUM(CASE Tipo WHEN ''' + @colRealOfi + ''' THEN Valor END) AS ' + @colRealOfi
							+ ', SUM(CASE Tipo WHEN ''' + @colDiff    + ''' THEN Valor END) AS ' + @colDiff
							+ ', SUM(CASE Tipo WHEN ''' + @colTendOfi + ''' THEN Valor END) AS ' + @colTendOfi

		END

		SET @mes = @mes + 1

	END
	
	--
	-- Carrega as colunas de valores Acumulados, conforme o parâmetro @opção
	-----------------------------------------------------------------------------------		
	IF	(@opcao = 'A')
	BEGIN

		SET @sql = @sql + ', SUM(CASE Tipo WHEN ''VLR_ORC_OFI_ACU'' THEN Valor END) AS VLR_ORC_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_ORC_GER_ACU'' THEN Valor END) AS VLR_ORC_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_ORC_TOT_ACU'' THEN Valor END) AS VLR_ORC_TOT_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_REL_OFI_ACU'' THEN Valor END) AS VLR_REL_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_REL_GER_ACU'' THEN Valor END) AS VLR_REL_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_REL_TOT_ACU'' THEN Valor END) AS VLR_REL_TOT_ACU'
						+ ', SUM(CASE Tipo WHEN ''DIF_REL_ORC_ACU'' THEN Valor END) AS DIF_REL_ORC_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_OFI_ACU'' THEN Valor END) AS VLR_TND_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_GER_ACU'' THEN Valor END) AS VLR_TND_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_TOT_ACU'' THEN Valor END) AS VLR_TND_TOT_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_OFI_FUT'' THEN Valor END) AS VLR_TND_OFI_FUT'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_GER_FUT'' THEN Valor END) AS VLR_TND_GER_FUT'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_TOT_FUT'' THEN Valor END) AS VLR_TND_TOT_FUT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_ORC_OFI'' THEN Valor END) AS VLR_SOM_ORC_OFI'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_ORC_GER'' THEN Valor END) AS VLR_SOM_ORC_GER'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_ORC_TOT'' THEN Valor END) AS VLR_SOM_ORC_TOT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_REL_OFI'' THEN Valor END) AS VLR_SOM_REL_OFI'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_REL_GER'' THEN Valor END) AS VLR_SOM_REL_GER'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_REL_TOT'' THEN Valor END) AS VLR_SOM_REL_TOT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_TND_OFI'' THEN Valor END) AS VLR_SOM_TND_OFI'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_TND_GER'' THEN Valor END) AS VLR_SOM_TND_GER'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_TND_TOT'' THEN Valor END) AS VLR_SOM_TND_TOT'

	END

	IF	(@opcao = 'G')
	BEGIN

		SET @sql = @sql + ', SUM(CASE Tipo WHEN ''VLR_ORC_GER_ACU'' THEN Valor END) AS VLR_ORC_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_REL_GER_ACU'' THEN Valor END) AS VLR_REL_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''DIF_REL_ORC_ACU'' THEN Valor END) AS DIF_REL_ORC_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_GER_ACU'' THEN Valor END) AS VLR_TND_GER_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_GER_FUT'' THEN Valor END) AS VLR_TND_GER_FUT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_ORC_GER'' THEN Valor END) AS VLR_SOM_ORC_GER'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_REL_GER'' THEN Valor END) AS VLR_SOM_REL_GER'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_TND_GER'' THEN Valor END) AS VLR_SOM_TND_GER'

	END

	IF	(@opcao = 'O')
	BEGIN

		SET @sql = @sql + ', SUM(CASE Tipo WHEN ''VLR_ORC_OFI_ACU'' THEN Valor END) AS VLR_ORC_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_REL_OFI_ACU'' THEN Valor END) AS VLR_REL_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''DIF_REL_ORC_ACU'' THEN Valor END) AS DIF_REL_ORC_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_OFI_ACU'' THEN Valor END) AS VLR_TND_OFI_ACU'
						+ ', SUM(CASE Tipo WHEN ''VLR_TND_OFI_FUT'' THEN Valor END) AS VLR_TND_OFI_FUT'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_ORC_OFI'' THEN Valor END) AS VLR_SOM_ORC_OFI'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_REL_OFI'' THEN Valor END) AS VLR_SOM_REL_OFI'
						+ ', SUM(CASE Tipo WHEN ''VLR_SOM_TND_OFI'' THEN Valor END) AS VLR_SOM_TND_OFI'

	END

	SET @sql = @sql + ' FROM #TAB_TMP_02'
					+ ' GROUP BY itpd_cd_estruturado, itpd_cd_ultnivel, itpd_tx_descricao, itpd_cd_estrutSM, itpd_tx_tipo'
					+ ' ORDER BY itpd_cd_estruturado'

	EXECUTE (@sql)

	TRUNCATE TABLE #TAB_TMP_03

	DROP TABLE #TAB_TMP_03

	TRUNCATE TABLE #TAB_TMP_02

	DROP TABLE #TAB_TMP_02

	TRUNCATE TABLE #TAB_TMP_01

	DROP TABLE #TAB_TMP_01

END

GO
