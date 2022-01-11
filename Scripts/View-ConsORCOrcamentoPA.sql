--
-- Alteração da View [dbo].[ConsORCOrcamentoPA] em função da alteração da tabela 
-- [dbo].[PlanoContas], com a inclusão da coluna plco_tx_GerencialOficial para 
-- tipificar contas contábeis como Gerenciais ou Oficiais
------------------------------------------------------------------------------------
-- USE [admfin_qualidados_prod]
-- GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

-------------------------------------------------------------------------------------------
CREATE OR ALTER  VIEW [dbo].[ConsORCOrcamentoPA]
AS

	SELECT     
		ItensPDiversos.itpd_cd_estruturado, 
		ItensPDiversos.itpd_cd_EstrutSM, 
		ISNULL(SUM(Orcamento.orca_vl_valor), 0) 			AS VALOR, 
		Orcamento.orca_nr_Ano, 
		Orcamento.orca_nr_Mes, 
		Orcamento.orca_nr_Revisao, 
		Orcamento.cere_cd_PCR, 
		Orcamento.orca_dt_revisao, 
		Orcamento.orca_tx_UltRevisao, 
		PlanosDiversos.empr_cd_empresa, 
		CentroResultados.cere_cd_EstrutSM,
		ItensPDiversos.pldi_cd_codigo,
		ISNULL(Orcamento.orca_vl_administracao, 0.00)		AS orca_vl_administracao,
		PlanoContas.plco_tx_GerencialOficial
	FROM         
		PlanoContas 
		INNER JOIN
		RelacaoPlanos 		ON 	PlanoContas.plco_cd_Conta = RelacaoPlanos.plco_cd_Conta 
		INNER JOIN
		PlanosDiversos 		ON 	RelacaoPlanos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo 
		INNER JOIN
		Orcamento 			ON  PlanoContas.plco_cd_Conta = Orcamento.plco_cd_conta 
		INNER JOIN 
		ItensPDiversos 		ON 	PlanosDiversos.pldi_cd_codigo = ItensPDiversos.pldi_cd_codigo 
							AND	RelacaoPlanos.itpd_cd_item = ItensPDiversos.itpd_cd_item 
		INNER JOIN
		CentroResultados	ON Orcamento.cere_cd_PCR = CentroResultados.cere_cd_Pcr
	GROUP BY 
		ItensPDiversos.itpd_cd_estruturado, 
		Orcamento.orca_nr_Ano, 
		Orcamento.orca_nr_Mes, 
		Orcamento.orca_nr_Revisao, 
		Orcamento.cere_cd_PCR, 
		Orcamento.orca_dt_revisao, 
		Orcamento.orca_tx_UltRevisao, 
		PlanosDiversos.empr_cd_empresa, 
		ItensPDiversos.itpd_cd_EstrutSM, 
		CentroResultados.cere_cd_EstrutSM,
		ItensPDiversos.pldi_cd_codigo,
		Orcamento.orca_vl_administracao,
		PlanoContas.plco_tx_GerencialOficial
		
GO


