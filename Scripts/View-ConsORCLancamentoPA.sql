--
-- Alteração da View [dbo].[ConsORCLancamentoPA] em função da alteração da tabela 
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
CREATE OR ALTER  VIEW [dbo].[ConsORCLancamentoPA]
AS

	SELECT
		Lancamentos.lanc_dt_data, 
		ISNULL((CASE
					WHEN ((plco_cd_Debito IS NOT NULL)
					  AND (plco_cd_Debito = PlanoContas.plco_cd_Conta)) 
					THEN lanc_vl_valor END), 0) 						AS Debito, 
		ISNULL((CASE
					WHEN ((plco_cd_Credito IS NOT NULL)  
					  AND (plco_cd_Credito = PlanoContas.plco_cd_Conta)) 
					THEN lanc_vl_valor END), 0) 						AS Credito, 
		Lancamentos.plco_cd_Debito, 
		Lancamentos.cere_cd_PcrDebitar, 
		Lancamentos.plco_cd_Credito, 
		Lancamentos.cere_cd_PcrCreditar, 
		Lancamentos.lanc_tx_DescCustos, 
		Lancamentos.iden_cd_Projeto, 
		ItensPDiversos.itpd_cd_estruturado, 
		ItensPDiversos.itpd_cd_estrutSM, 
		PlanoContas.natu_cd_Natureza, 
		Identificadores.iden_tx_Descricao, 
		CR_Debito.cere_cd_EstrutSM 										AS CodPCREstSMDebito, 
		CR_Credito.cere_cd_EstrutSM 									AS CodPCREstSMCredito, 
		Lancamentos.empr_cd_empresa, 
		ItensPDiversos.itpd_cd_estrutSM 								AS plco_cd_EstrutSM, 
		ItensPDiversos.pldi_cd_codigo,
		PlanoContas.plco_tx_GerencialOficial
	FROM
		RelacaoPlanos 
		INNER JOIN
		PlanoContas 				ON  RelacaoPlanos.plco_cd_Conta		= PlanoContas.plco_cd_Conta 
		INNER JOIN
		ItensPDiversos 				ON  RelacaoPlanos.itpd_cd_item		= ItensPDiversos.itpd_cd_item 
		INNER JOIN
		Lancamentos 				ON  PlanoContas.plco_cd_Conta		= Lancamentos.plco_cd_Debito 
									OR  PlanoContas.plco_cd_Conta		= Lancamentos.plco_cd_Credito 
		LEFT OUTER JOIN
		CentroResultados CR_Debito 	ON  Lancamentos.cere_cd_PcrDebitar	= CR_Debito.cere_cd_Pcr 
		LEFT OUTER JOIN
		CentroResultados CR_Credito	ON  Lancamentos.cere_cd_PcrCreditar	= CR_Credito.cere_cd_Pcr 
		LEFT OUTER JOIN
		Identificadores 			ON  Lancamentos.iden_cd_Projeto		= Identificadores.iden_cd_Projeto

GO


