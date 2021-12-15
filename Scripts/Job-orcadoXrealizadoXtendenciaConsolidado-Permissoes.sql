-- 
-- Job-orcadoXrealizadoXtendenciaConsolidado-Permissoes.sql
-- Job para inserir rotinas e habilitações para as altereções executados no QualiOrc
------------------------------------------------------------------------------------
USE [admfin_qualidados_prod]
GO

--  Inclusão de rotina
------------------------------------------------------------------------------------
insert	into [admfin_qualidados_prod].[dbo].[Rotinas] 
		([roti_tx_Programa], [roti_tx_Ordem], [roti_tx_Classificacao], [roti_tx_Descricao], [roti_tx_Modulo]) 
		values ('FrmRelOrcadoRealizadoTendenciaCons', 1, 'Relatórios', 'Orçado X Realizado X Tendência Consolidado', 'QualiOrc');

insert	into [admfin_qualidados_prod].[dbo].[Rotinas] 
		([roti_tx_Programa], [roti_tx_Ordem], [roti_tx_Classificacao], [roti_tx_Descricao], [roti_tx_Modulo]) 
		values ('FrmRelOrcaRealTendGerOfiCons', 1, 'Relatórios', 'Orçado X Realizado X Tendência Gerencial/Oficial Consolidado', 'QualiOrc');


--  Inclusão da permissão de uso para o usuário Administrador (15)
------------------------------------------------------------------------------------
insert	into [admfin_qualidados_prod].[dbo].[Habilitacoes]
		([func_cd_Operador], [roti_tx_Programa], [roti_tx_Ordem], [habi_bl_Habilitado]) 
		values (15, 'FrmRelOrcadoRealizadoTendenciaCons', 1, 'S');

insert	into [admfin_qualidados_prod].[dbo].[Habilitacoes]
		([func_cd_Operador], [roti_tx_Programa], [roti_tx_Ordem], [habi_bl_Habilitado]) 
		values (15, 'FrmRelOrcaRealTendGerOfiCons', 1, 'S');

