VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelPAAssociacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Associação de Plano Alternativo e Plano de Contas"
   ClientHeight    =   1545
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5190
   Icon            =   "FrmRelPAAssociacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1545
   ScaleWidth      =   5190
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraPlanoAlternativo 
      Caption         =   "Plano Alternativo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   5055
      Begin MSDataListLib.DataCombo CboPlanoAlternativo 
         Bindings        =   "FrmRelPAAssociacao.frx":2AFA
         Height          =   315
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "pldi_tx_descricao"
         BoundColumn     =   "pldi_cd_codigo"
         Text            =   "CboPlanoAlternativo"
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   345
      Left            =   2820
      TabIndex        =   1
      Top             =   1020
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   345
      Left            =   4020
      TabIndex        =   0
      Top             =   1020
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc DatPlanoAlternativo 
      Height          =   330
      Left            =   0
      Top             =   1020
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatPlanoAlternativo"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmRelPAAssociacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
   
   Unload Me
   
End Sub

Private Sub CmdImprimir_Click()
    
  Dim XLO_NAORELACIONADO As New ADODB.Recordset
  
  Me.MousePointer = vbHourglass

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsORCRelPAAssociacao WHERE pldi_cd_Codigo= " & CboPlanoAlternativo.BoundText, , adCmdText)
  If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  Set XLO_NAORELACIONADO = ConexaoRelatorio.Execute("SELECT plco_cd_Estruturado,plco_tx_DescContabil FROM planocontas WHERE plco_cd_Conta NOT IN (SELECT plco_cd_Conta FROM RelacaoPlanos WHERE pldi_cd_Codigo= " & CboPlanoAlternativo.BoundText & " AND empr_cd_empresa = " & PCodEmpresa & ") AND plco_tx_tipo ='A'  AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_Estruturado", , adCmdText)

  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Associação de Plano Alternativo e Plano de Contas"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPAAssociacao.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_NAORELACIONADO, "NaoRelacionados"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault
  
End Sub

Private Sub Form_Load()
  
  subConectarControleDadosNV DatPlanoAlternativo, "SELECT pldi_cd_Codigo,pldi_tx_Descricao FROM PlanosDiversos ORDER BY pldi_tx_Descricao", Estatico
  
  If DatPlanoAlternativo.Recordset.EOF Then
    CmdImprimir.Enabled = False
  Else
    CboPlanoAlternativo.Text = DatPlanoAlternativo.Recordset!pldi_tx_Descricao
  End If
  
End Sub
