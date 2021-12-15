--  Inclusão de rotina
insert into [admfin_qualidados_prod].[dbo].[Rotinas] ([roti_tx_Programa],[roti_tx_Ordem],[roti_tx_Classificacao],[roti_tx_Descricao],[roti_tx_Modulo]) 
		 values ('TelaPDiversosSaldo',1,'Movimentação','Visualizar Saldos','QualiOrc');
insert into [admfin_qualidados_prod].[dbo].[Rotinas] ([roti_tx_Programa],[roti_tx_Ordem],[roti_tx_Classificacao],[roti_tx_Descricao],[roti_tx_Modulo]) 
		 values ('FrmInclusaoSaldoPAlternativo',1,'Movimentação','Visualizar Saldos','QualiOrc');
insert into [admfin_qualidados_prod].[dbo].[Rotinas] ([roti_tx_Programa],[roti_tx_Ordem],[roti_tx_Classificacao],[roti_tx_Descricao],[roti_tx_Modulo]) 
		 values ('TelaSaldoPAlternativos',1,'Movimentação','Visualizar Saldos','QualiOrc');

--  Inclusão da permissão
insert into [admfin_qualidados_prod].[dbo].[Habilitacoes] (func_cd_Operador,roti_tx_Programa,roti_tx_Ordem,habi_bl_Habilitado) values (15,'TelaPDiversosSaldo',1,'S');
insert into [admfin_qualidados_prod].[dbo].[Habilitacoes] (func_cd_Operador,roti_tx_Programa,roti_tx_Ordem,habi_bl_Habilitado) values (15,'FrmInclusaoSaldoPAlternativo',1,'S');
insert into [admfin_qualidados_prod].[dbo].[Habilitacoes] (func_cd_Operador,roti_tx_Programa,roti_tx_Ordem,habi_bl_Habilitado) values (15,'TelaSaldoPAlternativos',1,'S');
