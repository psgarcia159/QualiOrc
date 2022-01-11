/****** Object:  Table [dbo].[PlanosDiversosSaldo]    Script Date: 10/11/2021 20:52:56 ******/
-- USE [admfin_qualidados_prod]
-- GO

DROP TABLE IF EXISTS [dbo].[PlanosDiversosSaldo]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

SET ANSI_PADDING ON
GO

CREATE TABLE [dbo].[PlanosDiversosSaldo](
	[plds_cd_pldSaldo] [int] IDENTITY(1,1) NOT NULL,
	[plds_nr_ano] [int] NOT NULL,
	[cere_cd_Pcr] [varchar](8) NOT NULL,
	[pldi_cd_codigo] [int] NOT NULL,
 CONSTRAINT [PK_PlanosDiversosSaldo] PRIMARY KEY CLUSTERED 
(
	[plds_cd_pldSaldo] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, FILLFACTOR = 80) ON [PRIMARY]
) ON [PRIMARY]

GO

SET ANSI_PADDING OFF
GO

ALTER TABLE [dbo].[PlanosDiversosSaldo]  WITH CHECK ADD  CONSTRAINT [FK_PlanosDiversosSaldo_CentroResultados] FOREIGN KEY([cere_cd_Pcr])
REFERENCES [dbo].[CentroResultados] ([cere_cd_Pcr])
GO

ALTER TABLE [dbo].[PlanosDiversosSaldo] CHECK CONSTRAINT [FK_PlanosDiversosSaldo_CentroResultados]
GO

ALTER TABLE [dbo].[PlanosDiversosSaldo]  WITH CHECK ADD  CONSTRAINT [FK_PlanosDiversosSaldo_PlanosDiversos] FOREIGN KEY([pldi_cd_codigo])
REFERENCES [dbo].[PlanosDiversos] ([pldi_cd_codigo])
GO

ALTER TABLE [dbo].[PlanosDiversosSaldo] CHECK CONSTRAINT [FK_PlanosDiversosSaldo_PlanosDiversos]
GO

SET ANSI_PADDING OFF
GO