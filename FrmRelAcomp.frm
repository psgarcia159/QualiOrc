VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelAcomp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Acompanhamento de Lucratividade"
   ClientHeight    =   2055
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10095
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelAcomp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2055
   ScaleWidth      =   10095
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2640
      Top             =   2160
      Visible         =   0   'False
      Width           =   2355
      _ExtentX        =   4154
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
      Caption         =   "DatPcr"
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
   Begin VB.Frame fraPeriodo 
      Caption         =   " Período (Venc./Pagto.): "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   4335
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   780
         TabIndex        =   10
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   120324099
         CurrentDate     =   37873
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2940
         TabIndex        =   12
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         Format          =   120324099
         CurrentDate     =   37873
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2280
         TabIndex        =   13
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   555
      End
   End
   Begin VB.Frame frmGrafico 
      Caption         =   "Tipo do Gráfico: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4920
      TabIndex        =   2
      Top             =   120
      Width           =   4395
      Begin VB.CommandButton cmdGrafico 
         Caption         =   "Alterar..."
         Height          =   315
         Left            =   2700
         TabIndex        =   3
         Top             =   240
         Width           =   1155
      End
      Begin VB.Label lblGrafico 
         Caption         =   "Label1"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   300
         Width           =   2175
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   8160
      TabIndex        =   1
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   6840
      TabIndex        =   0
      Top             =   1560
      Width           =   1215
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   1200
      TabIndex        =   4
      Top             =   1080
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "FrmRelAcomp.frx":2AFA
      Height          =   330
      Left            =   2040
      TabIndex        =   5
      Top             =   1080
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "cere_cd_estruturado"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand cmdLimpaPcr 
      Height          =   315
      Left            =   9480
      TabIndex        =   6
      Top             =   1070
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelAcomp.frx":2B0F
      Picture         =   "FrmRelAcomp.frx":2B2B
   End
   Begin VB.Label LblPcr 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro Custo:"
      Height          =   195
      Left            =   60
      TabIndex        =   7
      Top             =   1125
      Width           =   1080
   End
End
Attribute VB_Name = "FrmRelAcomp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private funciton
Option Explicit

Dim XFI_GRAFICO As Integer
Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
        CboPcr.BoundText = MskPcr.Text
        CboPcr.SetFocus
        Exit Sub
    End If
    MskPcr.Text = CboPcr.BoundText
  End If
End Sub
Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdGrafico_Click()
  XFI_GRAFICO = funEscolherGrafico(0, 1)
  lblGrafico.Caption = funNomeGrafico(XFI_GRAFICO)
End Sub


Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo As String
  Dim FiltroCCusto As String
  
  Dim XLI_MES As Integer
  Dim XLI_ANO As Integer
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  Dim XLO_RSGRAFICO As ADODB.Recordset
   
  With XLO_COMANDO
    .CommandText = "sp_Acompanhamento_Faturamento"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Codigo da empresa
  XLO_COMANDO.Parameters(1).Value = PCodEmpresa
  
  'Período
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XLO_COMANDO.Parameters(2).Value = CVDate("01/" & Format$(dtpInicio.Value, "MM/yy"))
    XLI_MES = Int(Format$(dtpFim.Value, "MM"))
    XLI_ANO = Int(Format$(dtpFim.Value, "yy"))
    If XLI_MES = 12 Then
        XLI_MES = 1
        XLI_ANO = XLI_ANO + 1
    Else
        XLI_MES = XLI_MES + 1
    End If
    XLO_COMANDO.Parameters(3).Value = CVDate("01/" & Str(XLI_MES) & "/" & Str(XLI_ANO)) - 1
    FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "MM/yy") & " a " & Format$(dtpFim.Value, "MM/yy")
  ElseIf (Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value)) Then
    XLO_COMANDO.Parameters(2).Value = CVDate("01/" & Format$(dtpInicio.Value, "MM/yy"))
    FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "MM/yy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XLI_MES = Int(Format$(dtpFim.Value, "MM"))
    XLI_ANO = Int(Format$(dtpFim.Value, "yy"))
    If XLI_MES = 12 Then
        XLI_MES = 1
        XLI_ANO = XLI_ANO + 1
    Else
        XLI_MES = XLI_MES + 1
    End If
    XLO_COMANDO.Parameters(3).Value = CVDate("01/" & Str(XLI_MES) & "/" & Str(XLI_ANO)) - 1
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "DATA <= " & FunNuloData(XLO_COMANDO.Parameters(3).Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "MM/yy")
  Else
    FiltroPeriodo = "Período: Geral"
  End If
  
  
   'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    
   
    XLO_COMANDO.Parameters(4).Value = DatPcr.Recordset.Fields("cere_cd_Pcr")
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  
  
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  Set XLO_RSGRAFICO = XGO_RSRELATORIO
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelAcompanhamento.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCentroCusto").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("Titulo").Text = Chr(34) & "Acompanhamento de Lucratividade - Base Caixa Orçamento" & Chr(34)
  End With
  
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSGRAFICO, "grafico"
    .subAlterarTipoGrafico XGR_RELATORIO, "Grafico", XFI_GRAFICO
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  Me.MousePointer = vbDefault
  
  
  Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimpaPcr_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
  
End Sub

Private Sub Form_Load()
  
  'Carrega o recordset dos Centro de Custos
    If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamento", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If
  'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico

  
  'Defino o tipo do gráfico padrão
  XFI_GRAFICO = 0
  lblGrafico.Caption = funNomeGrafico(XFI_GRAFICO)
 

  'Define o período
  dtpInicio.Value = Format(Now, "\01/\01/yy")
  dtpFim.Value = Format(Now, "\01/\12/yy")
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If MskPcr.Text <> "" Then
    If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
        MskPcr.Text = funFormataCCusto(MskPcr.Text)
    End If
    MskPcr.Mask = pPCRmascara
    MskPcr.PromptInclude = True
    CboPcr.BoundText = MskPcr.Text
    If CboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If MskPcr.Visible = True Then MskPcr.SetFocus
    End If
  End If
  MskPcr.PromptInclude = True
End Sub


