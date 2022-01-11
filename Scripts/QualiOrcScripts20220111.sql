/*
	SQLScripts.sql

	Template de script para execução de múltiplos SQLs no mesmo SCHEMA (Database)
	-----------------------------------------------------------------------------

	Obs.:
	
			=====================================================================
			ESTE SCRIPT DEVE RODAR EM MODO SQLCMD NO SQL Server Management Studio
			=====================================================================
			- Para habilitar este modo, no menu Consulta (ou Query), selecionar o
			  Modo SQLCMD

			- Substituir o nome do SCHEMA (<DatabaseName>) pelo nome do banco a
			  atualizar (admfin_qualidados_xxxx)
			
			- Revisar e/ou corrigir o PATH dos scripts, antes da execução
			
			- Inserir as linhas referentes aos scripts a serem executados, na 
			  ordem desejada

			- Se os scripts não contiverem "GO" ao seu final, adicionar "GO" após
			  a linha co :r <script> (ver exemplo abaixo)
			  
			- Nos scripts a serem executados, remover ou comentar a linha USE ...

			- Uma vez editado, salve o arquivo com um nome que individualize a 
			  atualização, como por exemplo Scripts<Modulo><AAAAMMDD>.sql, 
			  preferivelmente no mesmo diretório onde residem os scripts a executar


	Exemplo:

		USE admfin_qualidados_prod
		...
		-- Definição do(s) path(s) dos scripts a serem executados
		:setvar path1 "C:\Users\psgar\OneDrive\Documentos\SQL Server Management Studio"
		:setvar path2 "C:\Temp"
		...
		-- Lista dos scripts a serem executados, na ordem informada
		:r $(path1)\SQLQuery1.sql
		:r C:\SQLScripts\SQLQuery2.sql
		GO
		:r $(path2)\SQLQuery3.sql
		...
		GO
		
*/

USE admfin_qualidados_Union
GO

:On Error exit


-- Definição do(s) path(s) dos scripts a serem executados
------------------------------------------------------------
:setvar path "C:\ProjetoQualidados\RepositorioGit\QualiOrc\Scripts"


-- Lista dos scripts a serem executados, na ordem informada
------------------------------------------------------------
:r	$(path)\Table-ItensPDiversos_Formula.sql

:r	$(path)\Table-PlanosDiversosSaldo.sql

:r	$(path)\Table-ItensPDiversosSaldo.sql

:r	$(path)\Function-fcn_get_formula.sql

:r	$(path)\View-ConsORCLancamentoPA.sql

:r	$(path)\View-ConsORCOrcamentoPA.sql

:r	$(path)\Procedure-sp_get_formula.sql

:r	$(path)\Procedure-sp_sel_orcadoXrealizadoXtendencia.sql

:r	$(path)\Procedure-sp_sel_orcadoXrealizadoXtendenciaConsolidado.sql

:r	$(path)\Procedure-sp_sel_orcadoXrealizadoXtendenciaGerOfiCons.sql

:r	$(path)\Job-orcadoXrealizadoXtendencia-Permissoes.sql

:r	$(path)\Job-SaldoContasAlternativas-PermissoesTelas.sql

:r	$(path)\Job-CadastroOperacoes-PermissoesTelas.sql

:r	$(path)\Job-orcadoXrealizadoXtendenciaConsolidado-Permissoes.sql


GO
