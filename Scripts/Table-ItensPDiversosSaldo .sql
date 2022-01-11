-- USE [admfin_qualidados_prod]
-- GO

DROP TABLE IF EXISTS [dbo].[ItensPDiversosSaldo]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE TABLE [dbo].[ItensPDiversosSaldo](
	[ipds_cd_ipdSaldo] 			[int] IDENTITY(1,1)	NOT NULL,
	[ipds_vl_SaldoOficial] 		[decimal](18, 2) 		NULL,
	[ipds_vl_SaldoGerencial] 	[decimal](18, 2) 		NULL,
	[plds_cd_pldSaldo] 			[int] 				NOT NULL,
	[itpd_cd_item] 				[int] 				NOT NULL,
 CONSTRAINT [PK_ItensPDiversosSaldo] PRIMARY KEY CLUSTERED 
(
	[ipds_cd_ipdSaldo] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, FILLFACTOR = 80) ON [PRIMARY]
) ON [PRIMARY]

GO

ALTER TABLE [dbo].[ItensPDiversosSaldo]  WITH CHECK ADD  CONSTRAINT [FK_ItensPDiversosSaldo_ItensPDiversos] FOREIGN KEY([itpd_cd_item])
REFERENCES [dbo].[ItensPDiversos] ([itpd_cd_item])
GO

ALTER TABLE [dbo].[ItensPDiversosSaldo] CHECK CONSTRAINT [FK_ItensPDiversosSaldo_ItensPDiversos]
GO

ALTER TABLE [dbo].[ItensPDiversosSaldo]  WITH CHECK ADD  CONSTRAINT [FK_ItensPDiversosSaldo_PlanosDiversosSaldo] FOREIGN KEY([plds_cd_pldSaldo])
REFERENCES [dbo].[PlanosDiversosSaldo] ([plds_cd_pldSaldo])
GO

ALTER TABLE [dbo].[ItensPDiversosSaldo] CHECK CONSTRAINT [FK_ItensPDiversosSaldo_PlanosDiversosSaldo]
GO
