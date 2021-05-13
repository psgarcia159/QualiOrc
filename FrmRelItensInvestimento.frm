VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelItensInvestimento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itens de Investimento"
   ClientHeight    =   3285
   ClientLeft      =   1515
   ClientTop       =   2865
   ClientWidth     =   8820
   Icon            =   "FrmRelItensInvestimento.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3285
   ScaleWidth      =   8820
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   5940
      Top             =   1515
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
   Begin MSAdodcLib.Adodc DatRevisao 
      Height          =   330
      Left            =   4410
      Top             =   2355
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      Caption         =   "DatRevisao"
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
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   135
      TabIndex        =   13
      Top             =   1260
      Width           =   8550
      Begin VB.CheckBox ChkUltRevisao 
         Caption         =   "Última"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1260
         TabIndex        =   5
         Top             =   1110
         Value           =   1  'Checked
         Width           =   780
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1215
         TabIndex        =   2
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelItensInvestimento.frx":2AFA
         Height          =   330
         Left            =   2100
         TabIndex        =   3
         Top             =   270
         Width           =   5955
         _ExtentX        =   10504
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
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   330
         Left            =   8085
         TabIndex        =   4
         Top             =   270
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelItensInvestimento.frx":2B0F
         Picture         =   "FrmRelItensInvestimento.frx":2F61
      End
      Begin MSDataListLib.DataCombo CboRevisao 
         Bindings        =   "FrmRelItensInvestimento.frx":3073
         Height          =   315
         Left            =   2085
         TabIndex        =   6
         Top             =   1080
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DescCombo"
         BoundColumn     =   "orca_nr_Revisao"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimpar 
         Height          =   330
         Left            =   8085
         TabIndex        =   19
         Top             =   675
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelItensInvestimento.frx":308C
         Picture         =   "FrmRelItensInvestimento.frx":34DE
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   330
         Left            =   1215
         TabIndex        =   20
         Top             =   675
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmRelItensInvestimento.frx":35F0
         Height          =   330
         Left            =   2100
         TabIndex        =   21
         Top             =   675
         Width           =   5955
         _ExtentX        =   10504
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   3060
         Top             =   585
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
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
         Caption         =   "DatConta"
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
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   22
         Top             =   720
         Width           =   1125
      End
      Begin VB.Label LblRevisao 
         Alignment       =   1  'Right Justify
         Caption         =   "Revisão:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   90
         TabIndex        =   15
         Top             =   1140
         Width           =   1125
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   75
         TabIndex        =   14
         Top             =   315
         Width           =   1125
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7440
      TabIndex        =   8
      Top             =   2820
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6165
      TabIndex        =   7
      Top             =   2820
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Height          =   1050
      Left            =   135
      TabIndex        =   9
      Top             =   135
      Width           =   8550
      _Version        =   65536
      _ExtentX        =   15081
      _ExtentY        =   1852
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraTipoRel 
         Caption         =   "Tipo de Relatório:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   255
         TabIndex        =   16
         Top             =   60
         Width           =   3015
         Begin VB.OptionButton OptSinteticoAnual 
            Caption         =   "Anual"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   1785
            TabIndex        =   18
            Top             =   375
            Width           =   810
         End
         Begin VB.OptionButton OptMensal 
            Caption         =   "Mensal"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   390
            TabIndex        =   17
            Top             =   375
            Value           =   -1  'True
            Width           =   810
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   3435
         TabIndex        =   10
         Top             =   60
         Width           =   2535
         Begin MSMask.MaskEdBox MskAno 
            Height          =   330
            Left            =   1665
            TabIndex        =   1
            Top             =   300
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "9999"
            PromptChar      =   " "
         End
         Begin MSMask.MaskEdBox MskMes 
            Height          =   330
            Left            =   720
            TabIndex        =   0
            Top             =   300
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   2
            Mask            =   "99"
            PromptChar      =   " "
         End
         Begin VB.Label LblAno 
            Alignment       =   1  'Right Justify
            Caption         =   "Ano:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1230
            TabIndex        =   12
            Top             =   345
            Width           =   375
         End
         Begin VB.Label LblMes 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   345
            Width           =   540
         End
      End
   End
End
Attribute VB_Name = "FrmRelItensInvestimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub subPegaRevisao()
    Dim XLT_CONDICAO As String
    Dim XLT_SQL As String
    
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
        'XLT_CONDICAO = "WHERE cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
        XLT_CONDICAO = "WHERE cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
        If Trim(MskMes.Text) <> "" Then
            XLT_CONDICAO = XLT_CONDICAO & " AND orca_nr_mes = " & MskMes.Text
        End If
        XLT_CONDICAO = XLT_CONDICAO & " AND orca_nr_ano = " & MskAno.Text
        XLT_SQL = "SELECT * FROM ConsORCComboRevisao " & XLT_CONDICAO
        XLT_SQL = XLT_SQL & " ORDER BY orca_nr_ano, orca_nr_mes, orca_nr_revisao DESC"
        subConectarControleDadosNV DatRevisao, XLT_SQL, Estatico
        If DatRevisao.Recordset.EOF Then
            MsgBox "Não existe orçamento cadastrado para este Centro de Custo no mês especificado.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskPcr.Text = ""
            CboPcr.Text = ""
            If MskPcr.Visible = True Then CboPcr.SetFocus
            CboRevisao.BoundText = ""
            CboRevisao.Text = ""
        Else
            CboRevisao.BoundText = DatRevisao.Recordset.Fields("orca_dt_revisao")
            CboRevisao.Text = DatRevisao.Recordset.Fields("DescCombo")
        End If
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            ChkUltRevisao.Value = 1
            CboRevisao.Enabled = False
        Else
            CboRevisao.Enabled = True
        End If
    Else
        CboRevisao.BoundText = ""
        CboRevisao.Text = ""
    End If
    MskPcr.PromptInclude = False
End Sub

Private Sub CboPcr_LostFocus()
  MskPcr_LostFocus
End Sub



Private Sub ChkUltRevisao_Click()
    If ChkUltRevisao.Value = 0 Then
        CboRevisao.Enabled = True
    Else
        CboRevisao.Enabled = False
    End If
End Sub


Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo, FiltroMoeda, FiltroCCusto  As String
  Dim XLO_SUBRELATORIO As ADODB.Recordset
  Dim XLB_TEMVALOR As Boolean
  
  Dim XLT_SQL                 As String   'SQL usado no relatório
  Dim XLT_CONDICAOPC          As String   'Condição da tabela de Plano de Contas
  Dim XLT_CONDICAOORC         As String   'Condição da tabela de orçamento
  Dim XLT_CONSULTA            As String   'Consulta a ser usada
  Dim XLT_CONDICAOORCano(12)  As String   'Condição para cada mês da tabela anual
  Dim XLI_X                   As Integer
  
  Me.MousePointer = vbHourglass
  
  'Verificações
  If Trim(MskAno.Text) = "" Then
    MsgBox "O Ano é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    MskAno.SetFocus
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  If ChkUltRevisao.Value = False And CboRevisao.BoundText = "" Then
    MsgBox "A definição da Revisão é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    CboRevisao.SetFocus
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  XLT_CONSULTA = "ConsORCItensInvestimento"
  
  XLT_SQL = ""
  
  XLT_CONDICAOORC = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
          
  'Período
  If OptSinteticoAnual.Value = True Then
    FiltroPeriodo = "Período: " & MskAno.Text
  Else
    If Trim(MskMes.Text) <> "" Then
        XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_mes = " & MskMes.Text
        FiltroPeriodo = "Período: " & Trim(MskMes.Text) & "/" & Trim(MskAno.Text)
    Else
        FiltroPeriodo = "Período: " & Trim(MskAno.Text)
    End If
  End If
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
  
                  
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  Else
    FiltroCCusto = "Centro de Custo: Geral"
  End If
                
  'Revisão
  If ChkUltRevisao Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
  ElseIf CboRevisao.Text <> "" Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
  End If
  
  'Conta Contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
  End If
  
  XLT_SQL = "SELECT  * FROM " & XLT_CONSULTA & _
                " WHERE " & XLT_CONDICAOORC & _
                " ORDER BY plco_cd_estruturado "
        
  FrmVisRelatorios.Caption = "Itens de Investimento"
    
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  If OptMensal.Value Then
    XLB_TEMVALOR = False
    While (Not XGO_RSRELATORIO.EOF) And (Not XLB_TEMVALOR)
      If XGO_RSRELATORIO("itin_vl_valor").Value <> 0 Then XLB_TEMVALOR = True
      XGO_RSRELATORIO.MoveNext
    Wend
    If Not XLB_TEMVALOR Then
      MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
    End If
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelItensInvestimento.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    '.GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    '.GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  Me.MousePointer = vbDefault
End Sub


Private Sub CmdLimpar2_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr = ""
    MskPcr.PromptInclude = True
End Sub

Private Sub Form_Activate()
  Set Formulario = FrmRelItensInvestimento
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelItensInvestimento"
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and plco_tx_classificacao = 'I' ORDER BY plco_tx_desccontabil", Estatico
    
    MskAno.Text = Format(Date, "YYYY")
    MskMes.Text = Format(Date, "MM")
    Set Formulario = FrmRelItensInvestimento
    
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    MskPcr.Text = CboPcr.BoundText
  End If
End Sub

Private Sub MskAno_LostFocus()
  If Trim(MskAno.Text) = "" Then
    MsgBox "O ano deve ser definido.", vbCritical + vbOKOnly, "ATENÇÃO"
    MskAno.SetFocus
  End If
  Call subPegaRevisao
End Sub

Private Sub MskMes_LostFocus()
  If Trim(MskMes.Text) <> "" Then
    If (Not IsNumeric(MskMes.Text)) Or (CInt(MskMes.Text) < 1 Or CInt(MskMes.Text) > 12) Then
      MsgBox "Este não é um mês válido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskMes.SetFocus
    End If
  Else
      MsgBox "Defina o mês.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskMes.SetFocus
  End If
  Call subPegaRevisao
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If MskPcr.Text <> "" Then
    MskPcr.Mask = pPCRmascara
    MskPcr.PromptInclude = True
    CboPcr.BoundText = MskPcr.Text
    If CboPcr.Text = "" Then
      MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
      If MskPcr.Visible = True Then MskPcr.SetFocus
    Else
      ChkUltRevisao.Enabled = True
      ChkUltRevisao.Value = 1
      CboRevisao.Enabled = False
      subPegaRevisao
    End If
  Else
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False
  End If
  MskPcr.PromptInclude = True
End Sub




Private Function funSQLAnualPC(XLT_CONSULTA As String, XLT_CONDICAOORCano As String, XLT_CONDICAOPC As String) As String
End Function

Private Sub OptMensal_Click()
    LblRevisao.Enabled = True
    ChkUltRevisao.Enabled = True
    CboRevisao.Enabled = True
    
    MskMes.Text = Format(Date, "MM")
End Sub

Private Sub OptSinteticoAnual_Click()
    LblRevisao.Enabled = False
    ChkUltRevisao.Value = 1
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False
    
    MskMes.Text = 12
End Sub


