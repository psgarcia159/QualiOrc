-- USE [admfin_qualidados_prod]
-- GO

-- ALTER TABLE [dbo].[ItensPDiversos_Formula] DROP CONSTRAINT [ITDI_ITPF]
-- GO

/****** Object:  Table [dbo].[ItensPDiversos_Formula]    Script Date: 25/10/2021 18:20:01 ******/
DROP TABLE IF EXISTS [dbo].[ItensPDiversos_Formula]
GO

/****** Object:  Table [dbo].[ItensPDiversos_Formula]    Script Date: 25/10/2021 18:20:01 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE TABLE [dbo].[ItensPDiversos_Formula](
	[itpf_cd_formula] 	[int] IDENTITY(1,1) NOT NULL,
	[itpd_cd_item] 		[int] 				NOT NULL,
	[itpf_formula_tx] 	[varchar](2048) 		NULL,
	CONSTRAINT [ITPFPK01] PRIMARY KEY CLUSTERED 
	(
		[itpf_cd_formula] ASC
	)
	WITH (
			PAD_INDEX 				= OFF,
			STATISTICS_NORECOMPUTE 	= OFF,
			IGNORE_DUP_KEY 			= OFF,
			ALLOW_ROW_LOCKS 		= ON,
			ALLOW_PAGE_LOCKS 		= ON,
			FILLFACTOR 				= 80
		 ) ON [PRIMARY]
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[ItensPDiversos_Formula]  
	WITH NOCHECK ADD CONSTRAINT [ITDI_ITPF] FOREIGN KEY([itpd_cd_item])
	REFERENCES [dbo].[ItensPDiversos] ([itpd_cd_item])
GO

ALTER TABLE [dbo].[ItensPDiversos_Formula] 
	CHECK CONSTRAINT [ITDI_ITPF]
GO

