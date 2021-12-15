--
-- Job para inserir rotinas e habilitações para as altereções executados no QualiOrc
------------------------------------------------------------------------------------

--  Inclusão de rotina
------------------------------------------------------------------------------------
insert	into [admfin_qualidados_prod].[dbo].[Rotinas] 
		([roti_tx_Programa], [roti_tx_Ordem], [roti_tx_Classificacao], [roti_tx_Descricao], [roti_tx_Modulo]) 
		values ('FrmRelOrcadoRealizadoTendencia', 1, 'Relatórios', 'Exportação Orçado X Realizado X Tendência', 'QualiOrc');


--  Inclusão da permissão de uso para o usuário Administrador (15)
------------------------------------------------------------------------------------
insert	into [admfin_qualidados_prod].[dbo].[Habilitacoes]
		([func_cd_Operador], [roti_tx_Programa], [roti_tx_Ordem], [habi_bl_Habilitado]) 
		values (15, 'FrmRelOrcadoRealizadoTendencia', 1, 'S');

