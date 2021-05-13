VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelOrcamentoFluxoCaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fluxo de Caixa - Orçado"
   ClientHeight    =   3390
   ClientLeft      =   1515
   ClientTop       =   2865
   ClientWidth     =   8820
   Icon            =   "FrmRelOrcamentosFluxoCaixa.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3390
   ScaleWidth      =   8820
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   5940
      Top             =   2460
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   6285
      Top             =   1320
      Visible         =   0   'False
      Width           =   1755
      _ExtentX        =   3096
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
      Caption         =   "DatMoedas"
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
      Left            =   3315
      Top             =   2940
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
   Begin MSAdodcLib.Adodc DatPAlternativo 
      Height          =   330
      Left            =   5820
      Top             =   300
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
      Caption         =   "DatPAlternativo"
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
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   690
      Left            =   135
      TabIndex        =   26
      Top             =   90
      Width           =   8535
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelOrcamentosFluxoCaixa.frx":2AFA
         Height          =   315
         Left            =   4320
         TabIndex        =   2
         Top             =   255
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "pldi_tx_descricao"
         BoundColumn     =   "pldi_cd_codigo"
         Text            =   ""
      End
      Begin VB.OptionButton OptAlternativo 
         Caption         =   "Plano Alternativo :"
         Height          =   285
         Left            =   2655
         TabIndex        =   1
         Top             =   285
         Width           =   1605
      End
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   765
         TabIndex        =   0
         Top             =   300
         Value           =   -1  'True
         Width           =   1965
      End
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
      Height          =   945
      Left            =   135
      TabIndex        =   20
      Top             =   1980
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
         TabIndex        =   12
         Top             =   840
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   780
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1200
         TabIndex        =   9
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelOrcamentosFluxoCaixa.frx":2B18
         Height          =   330
         Left            =   2085
         TabIndex        =   10
         Top             =   315
         Width           =   6000
         _ExtentX        =   10583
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
         Left            =   8100
         TabIndex        =   11
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelOrcamentosFluxoCaixa.frx":2B2D
         Picture         =   "FrmRelOrcamentosFluxoCaixa.frx":2F7F
      End
      Begin MSDataListLib.DataCombo CboRevisao 
         Bindings        =   "FrmRelOrcamentosFluxoCaixa.frx":3091
         Height          =   315
         Left            =   2085
         TabIndex        =   13
         Top             =   810
         Visible         =   0   'False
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
         TabIndex        =   24
         Top             =   870
         Visible         =   0   'False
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
         TabIndex        =   21
         Top             =   360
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
      TabIndex        =   15
      Top             =   2955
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
      TabIndex        =   14
      Top             =   2955
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Height          =   1095
      Left            =   135
      TabIndex        =   16
      Top             =   840
      Width           =   8550
      _Version        =   65536
      _ExtentX        =   15081
      _ExtentY        =   1931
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
      Begin VB.TextBox TxtSldAnterior 
         Height          =   330
         Left            =   1485
         TabIndex        =   28
         Top             =   675
         Width           =   1815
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
         Height          =   570
         Left            =   150
         TabIndex        =   17
         Top             =   60
         Width           =   3165
         Begin MSMask.MaskEdBox MskAno 
            Height          =   330
            Left            =   2160
            TabIndex        =   6
            Top             =   165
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
            Left            =   990
            TabIndex        =   5
            Top             =   165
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
            Left            =   1725
            TabIndex        =   19
            Top             =   210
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
            Left            =   390
            TabIndex        =   18
            Top             =   210
            Width           =   540
         End
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   870
         Left            =   3690
         TabIndex        =   22
         Top             =   60
         Width           =   4785
         _Version        =   65536
         _ExtentX        =   8440
         _ExtentY        =   1535
         _StockProps     =   14
         Caption         =   "Valores em:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkReal 
            Caption         =   "Real"
            Enabled         =   0   'False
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
            Left            =   315
            TabIndex        =   7
            Top             =   435
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelOrcamentosFluxoCaixa.frx":30AA
            Height          =   315
            Left            =   2115
            TabIndex        =   8
            Top             =   375
            Width           =   2490
            _ExtentX        =   4392
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   ""
         End
         Begin VB.Label LblMoeda 
            Alignment       =   1  'Right Justify
            Caption         =   "Indexador:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1155
            TabIndex        =   23
            Top             =   435
            Width           =   900
         End
      End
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
         Height          =   600
         Left            =   120
         TabIndex        =   25
         Top             =   60
         Visible         =   0   'False
         Width           =   1935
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
            Left            =   480
            TabIndex        =   3
            Top             =   285
            Width           =   810
         End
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
            Left            =   480
            TabIndex        =   4
            Top             =   600
            Value           =   -1  'True
            Width           =   810
         End
      End
      Begin VB.Label LblSldAnterior 
         Alignment       =   1  'Right Justify
         Caption         =   "Saldo Anterior:"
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
         Left            =   315
         TabIndex        =   27
         Top             =   720
         Width           =   1125
      End
   End
End
Attribute VB_Name = "FrmRelOrcamentoFluxoCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XGTREVISAO_SQL As String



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
        XGTREVISAO_SQL = XLT_SQL & " ORDER BY orca_nr_ano, orca_nr_mes, orca_nr_revisao DESC"
        'subConectarControleDadosNV DatRevisao, XGTREVISAO_SQL, Estatico
        'If DatRevisao.Recordset.EOF Then
        '    MsgBox "Não existe orçamento cadastrado para este Centro de Custo no mês especificado.", vbCritical + vbOKOnly, "ATENÇÃO"
        '    If MskPcr.Visible = True Then CboPcr.SetFocus
        '    CboRevisao.BoundText = ""
        '    CboRevisao.Text = ""
        '    CboPcr.Text = ""
        '    CboPcr.BoundText = ""
        '    MskPcr.Text = ""
        'Else
        '    CboRevisao.BoundText = DatRevisao.Recordset.Fields("orca_dt_revisao")
        '    CboRevisao.Text = DatRevisao.Recordset.Fields("DescCombo")
        'End If
        'If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        '    ChkUltRevisao.Value = 1
        '    CboRevisao.Enabled = False
        'Else
        '    CboRevisao.Enabled = True
        'End If
    'Else
    '    CboRevisao.BoundText = ""
    '    CboRevisao.Text = ""
    End If
    MskPcr.PromptInclude = False
End Sub

Private Sub CboPcr_LostFocus()
  MskPcr_LostFocus
End Sub

Private Sub ChkReal_Click()
  If ChkReal.Value = 0 Then
    CboMoedas.Enabled = True
  Else
    CboMoedas.Enabled = False
  End If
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
  Dim XLT_ChaveRelatorio      As String
  Dim XLT_SQL_INSTABORCADO    As String
  Dim VIRGULA As Boolean
  
  XLT_ChaveRelatorio = Format(Date + Time, "yyyymmddhhnnss") ' Incluir o nome da maquina do usuário
  
  Me.MousePointer = vbHourglass
  
  'Verificações
  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
    CboPAlternativo.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If Trim(MskAno.Text) = "" Then
    MsgBox "O Ano é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    MskAno.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If ChkReal.Value = False And CboMoedas.BoundText = "" Then
    MsgBox "O Indexador é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    CboMoedas.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If ChkUltRevisao.Value = False And CboRevisao.BoundText = "" Then
    MsgBox "A definição da Revisão é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    CboRevisao.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  
  
  subConectarControleDadosNV DatRevisao, XGTREVISAO_SQL, Estatico
        If DatRevisao.Recordset.EOF Then
            MsgBox "Não existe orçamento cadastrado para este Centro de Custo no mês especificado.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then CboPcr.SetFocus
                CboRevisao.BoundText = ""
                CboRevisao.Text = ""
         '       CboPcr.Text = ""
         '       CboPcr.BoundText = ""
        '        MskPcr.Text = ""
                FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
                Exit Sub
            Else
                CboRevisao.BoundText = DatRevisao.Recordset.Fields("orca_dt_revisao")
                CboRevisao.Text = DatRevisao.Recordset.Fields("DescCombo")
            End If
  
  'Pegar o SQL básico de acordo com a moeda e plano de contas

  If OptContabil.Value Then
      XLT_CONSULTA = "ConsORCOrcamentoPC_FCaixa"
  Else
     XLT_CONSULTA = "ConsORCOrcamentoPA_FCaixa"
     'XLT_CONSULTA = "ConsORCOrcamentoPA1"
  End If
  
  XLT_SQL = ""
  If OptContabil.Value Then
    XLT_CONDICAOPC = "PlanoContas.empr_cd_empresa =" & CStr(PCodEmpresa)
  Else
    XLT_CONDICAOPC = "empr_cd_empresa =" & CStr(PCodEmpresa)
  End If
  XLT_CONDICAOORC = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
  For XLI_X = 1 To 12
      XLT_CONDICAOORCano(XLI_X) = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
  Next
        
  'Período
  'If Trim(MskMes.Text) <> "" Then
  '    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_mes = " & MskMes.Text
  '    FiltroPeriodo = "Período: " & Trim(MskMes.Text) & "/" & Trim(MskAno.Text)
  'Else
  '    FiltroPeriodo = "Período: " & Trim(MskAno.Text)
  'End If
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
  If OptSinteticoAnual.Value Then FiltroPeriodo = "Período: " & MskAno.Text
  For XLI_X = 1 To 12
      XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_mes = " & CStr(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
  Next
                
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem

    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    Next
  Else
    FiltroCCusto = "Centro de Custo: Geral"
  End If
                
  'Moeda
  If CboMoedas.Text <> "" Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    FiltroMoeda = "Moeda: " + CboMoedas.Text
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    Next
  Else
    FiltroMoeda = "Moeda: Real"
  End If
  
  'Revisão
  If ChkUltRevisao Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
    Next
  ElseIf CboRevisao.Text <> "" Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
    Next
  End If
  
   If OptContabil.Value Then
      XLT_SQL = "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, natu_cd_natureza, plco_tx_classificacao, "
         
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR1) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR1, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR2) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR2, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR3) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR3, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR4) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR4, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR5) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR5, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR6) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR6, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR7) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR7, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR8) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR8, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR9) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR9, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR10) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR10, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR11) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR11, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR12) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR12, "
      
      
      VIRGULA = False
      
      For XLI_X = CInt(MskMes.Text) + 1 To 12
         VIRGULA = True
         If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
         Else
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
         End If
      Next
      
      If VIRGULA = False Then
        XLT_SQL = Mid(XLT_SQL, 1, Len(XLT_SQL) - 2) & Space(1)
      End If
      
      XLT_SQL = XLT_SQL & _
            "FROM  PlanoContas " & _
            "WHERE (" & XLT_CONDICAOPC & ") " & _
            "ORDER BY plco_cd_estruturado "
            
      'Monta os SQL de INSERT na tabela temporaria
      'Valor Orçado por Mês
      
      'For XLI_X = 1 To CInt(MskMes.Text)
         'If XLI_X = 12 Then
            XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO " & _
                             " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                             " plco_cd_EstrutSM, " & _
                             " isnull(sum(case orca_nr_mes when 1 then valor end),0) as valor1, " & _
                             " isnull(sum(case orca_nr_mes when 2 then valor end),0) as valor2, " & _
                             " isnull(sum(case orca_nr_mes when 3 then valor end),0) as valor3, " & _
                             " isnull(sum(case orca_nr_mes when 4 then valor end),0) as valor4, " & _
                             " isnull(sum(case orca_nr_mes when 5 then valor end),0) as valor5, " & _
                             " isnull(sum(case orca_nr_mes when 6 then valor end),0) as valor6, " & _
                             " isnull(sum(case orca_nr_mes when 7 then valor end),0) as valor7, " & _
                             " isnull(sum(case orca_nr_mes when 8 then valor end),0) as valor8, " & _
                             " isnull(sum(case orca_nr_mes when 9 then valor end),0) as valor9, " & _
                             " isnull(sum(case orca_nr_mes when 10 then valor end),0) as valor10, " & _
                             " isnull(sum(case orca_nr_mes when 11 then valor end),0) as valor11, " & _
                             " isnull(sum(case orca_nr_mes when 12 then valor end),0) as valor12 " & _
                             " FROM " & XLT_CONSULTA & _
                             " WHERE " & XLT_CONDICAOORC & _
                             " GROUP BY plco_cd_EstrutSM"
                             
            Conexao.Execute XLT_SQL_INSTABORCADO

            'XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR" & Trim(Str(XLI_X)) & " "
         
         'Else
         '   XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') " & _
                    ") AS VALOR" & Trim(Str(XLI_X)) & ", "
         'End If
      'Next

      FrmVisRelatorios.Caption = "Fluxo de Caixa Anual - Orçado"
  ElseIf OptAlternativo.Value Then
    
'      XLT_SQL = _
'          "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
'                 "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
'                 "itpd_tx_descricao AS plco_tx_DescContabil, " & _
'                 "empr_cd_empresa, " & _
'                 "natu_cd_natureza, " & _
'                 "itpd_tx_classificacao AS plco_tx_classificacao, " & _
'                 "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
'                 "itpd_tx_tipo AS plco_tx_Tipo, "
'
'      For XLI_X = 1 To CInt(MskMes.Text)
'        If XLI_X = 12 Then
'            XLT_SQL = XLT_SQL & _
'                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'                " WHERE " & XLT_CONSULTA & ".plco_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'                "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA_FCaixa.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & " "
'        Else
'            XLT_SQL = XLT_SQL & _
'                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'                " WHERE " & XLT_CONSULTA & ".plco_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'                "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA_FCaixa.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
'        End If
'      Next
'
'      For XLI_X = CInt(MskMes.Text) + 1 To 12
'         If XLI_X = 12 Then
'            XLT_SQL = XLT_SQL & _
'                "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
'         Else
'            XLT_SQL = XLT_SQL & _
'                "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
'         End If
'      Next
'
'      XLT_SQL = XLT_SQL & _
'            "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
'            "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
'            "WHERE (" & XLT_CONDICAOPC & ") " & _
'            "AND ItensPDiversos.pldi_cd_codigo = " & CboPAlternativo.BoundText & " " & _
'            "ORDER BY itpd_cd_estruturado "




'********************

    'XLT_SQL = "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, natu_cd_natureza, plco_tx_classificacao, "
      XLT_SQL = "SELECT  itpd_cd_estruturado AS plco_cd_estruturado, " & _
                    "itpd_cd_ultnivel AS plco_cd_UltNivel, itpd_tx_descricao  AS plco_tx_DescContabil, " & _
                    "empr_cd_Empresa, itpd_cd_EstrutSM AS plco_cd_EstrutSM, itpd_tx_tipo As plco_tx_Tipo," & _
                    "natu_cd_natureza, itpd_tx_classificacao AS plco_tx_classificacao,"
      
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR1) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR1, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR2) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR2, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR3) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR3, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR4) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR4, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR5) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR5, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR6) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR6, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR7) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR7, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR8) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR8, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR9) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR9, "
        
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR10) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR10, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR11) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR11, "
                    
      XLT_SQL = XLT_SQL & _
                "(SELECT  sum(VALOR12) FROM TAB_TMP_ORCADO " & _
                    " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
                    " plco_cd_EstrutSM LIKE (itpd_cd_EstrutSM + '%') " & _
                    ") AS VALOR12, "
                    
                   
      VIRGULA = False
      For XLI_X = CInt(MskMes.Text) + 1 To 12
         If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
         Else
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
         End If
      Next
      
         If VIRGULA = False Then
        XLT_SQL = Mid(XLT_SQL, 1, Len(XLT_SQL) - 2) & Space(1)
      End If
      
      
      XLT_SQL = XLT_SQL & _
            "FROM PlanosDiversos, ItensPDiversos " & _
            "WHERE PlanosDiversos.pldi_cd_codigo = ItensPDiversos.pldi_cd_codigo " & _
            "AND PlanosDiversos.empr_cd_empresa = " & PCodEmpresa & " " & _
            "AND PlanosDiversos.pldi_cd_codigo = " & CboPAlternativo.BoundText & " " & _
            "ORDER BY itpd_cd_estruturado "
            
      XLT_CONDICAOORC = XLT_CONDICAOORC & " AND pldi_cd_codigo =  " & CboPAlternativo.BoundText
      XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO " & _
                             " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                             " plco_cd_EstrutSM, " & _
                             " isnull(sum(case orca_nr_mes when 1 then valor end),0) as valor1, " & _
                             " isnull(sum(case orca_nr_mes when 2 then valor end),0) as valor2, " & _
                             " isnull(sum(case orca_nr_mes when 3 then valor end),0) as valor3, " & _
                             " isnull(sum(case orca_nr_mes when 4 then valor end),0) as valor4, " & _
                             " isnull(sum(case orca_nr_mes when 5 then valor end),0) as valor5, " & _
                             " isnull(sum(case orca_nr_mes when 6 then valor end),0) as valor6, " & _
                             " isnull(sum(case orca_nr_mes when 7 then valor end),0) as valor7, " & _
                             " isnull(sum(case orca_nr_mes when 8 then valor end),0) as valor8, " & _
                             " isnull(sum(case orca_nr_mes when 9 then valor end),0) as valor9, " & _
                             " isnull(sum(case orca_nr_mes when 10 then valor end),0) as valor10, " & _
                             " isnull(sum(case orca_nr_mes when 11 then valor end),0) as valor11, " & _
                             " isnull(sum(case orca_nr_mes when 12 then valor end),0) as valor12 " & _
                             " FROM " & XLT_CONSULTA & _
                             " WHERE " & XLT_CONDICAOORC & _
                             " GROUP BY plco_cd_EstrutSM"
                             
      Conexao.Execute XLT_SQL_INSTABORCADO

   FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual - Plano Alternativo"
  
  End If
  '******************************************************************************************
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  If OptMensal.Value Then
    XLB_TEMVALOR = False
    While (Not XGO_RSRELATORIO.EOF) And (Not XLB_TEMVALOR)
      If XGO_RSRELATORIO("VALOR").Value <> 0 Then XLB_TEMVALOR = True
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
  If OptMensal.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Mensal_FCaixa.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Anual_FCaixa.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("SaldoAnterior").Text = FunTrataFloat(FunNuloVal(TxtSldAnterior.Text))
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    If OptAlternativo.Value Then
      .GetItemByName("FTipo").Text = Chr(34) + "PA" + Chr(34)
      .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    Else
      .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  'Limpa a tabela temporária
  ConexaoRelatorio.Execute "DELETE FROM TAB_TMP_ORCADO WHERE CHAVE = '" & XLT_ChaveRelatorio & "'"
  
  Me.MousePointer = vbDefault
End Sub

Private Sub CmdImprimirANTIGO_Click()
  Dim FiltroPeriodo, FiltroMoeda, FiltroCCusto  As String
  Dim XLO_SUBRELATORIO As ADODB.Recordset
  Dim XLB_TEMVALOR As Boolean
  
  Dim XLT_SQL                 As String   'SQL usado no relatório
  Dim XLT_CONDICAOPC          As String   'Condição da tabela de Plano de Contas
  Dim XLT_CONDICAOORC         As String   'Condição da tabela de orçamento
  Dim XLT_CONSULTA            As String   'Consulta a ser usada
  Dim XLT_CONDICAOORCano(12)  As String   'Condição para cada mês da tabela anual
  Dim XLI_X                   As Integer
  
  FrmRelOrcamentoFluxoCaixa.MousePointer = vbHourglass
  
  'Relatorio utilizando indexador
  'If CboMoedas.Text <> "" Then SubUtilizarIndexador (FiltroMoeda)
  
  'Verificações
  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
    CboPAlternativo.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If Trim(MskAno.Text) = "" Then
    MsgBox "O Ano é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    MskAno.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If ChkReal.Value = False And CboMoedas.BoundText = "" Then
    MsgBox "O Indexador é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    CboMoedas.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  If ChkUltRevisao.Value = False And CboRevisao.BoundText = "" Then
    MsgBox "A definição da Revisão é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
    CboRevisao.SetFocus
    FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Pegar o SQL básico de acordo com a moeda e plano de contas
'  If ChkReal.Value And OptContabil.Value Then
'      XLT_CONSULTA = "ConsORCOrcamentoPC_FCaixa"
'  ElseIf (Not ChkReal.Value) And OptContabil.Value Then
'      XLT_CONSULTA = "ConsORCOrcamentoPCM"
'  ElseIf (ChkReal.Value) And OptAlternativo.Value Then
'      XLT_CONSULTA = "ConsORCOrcamentoPA"
'  ElseIf (Not ChkReal.Value) And OptAlternativo.Value Then
'      XLT_CONSULTA = "ConsORCOrcamentoPAM"
'  End If
  
  XLT_SQL = ""
  If OptContabil.Value Then
    XLT_CONDICAOPC = "PlanoContas.empr_cd_empresa =" & CStr(PCodEmpresa)
  Else
    XLT_CONDICAOPC = "empr_cd_empresa =" & CStr(PCodEmpresa)
  End If
  XLT_CONDICAOORC = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
  For XLI_X = 1 To 12
      XLT_CONDICAOORCano(XLI_X) = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
  Next
        
  'Período
  If Trim(MskMes.Text) <> "" Then
      XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_mes = " & MskMes.Text
      FiltroPeriodo = "Período: " & Trim(MskMes.Text) & "/" & Trim(MskAno.Text)
  Else
      FiltroPeriodo = "Período: " & Trim(MskAno.Text)
  End If
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
  If OptSinteticoAnual.Value Then FiltroPeriodo = "Período: " & MskAno.Text
  For XLI_X = 1 To 12
      XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_mes = " & CStr(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
  Next
                
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
'    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
'    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
'      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
'    For XLI_X = 1 To 12
'        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
'               " AND " & XLT_CONSULTA & ".cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
'    Next
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    Next
  Else
    FiltroCCusto = "Centro de Custo: Geral"
  End If
                
  'Moeda
  If CboMoedas.Text <> "" Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    FiltroMoeda = "Moeda: " + CboMoedas.Text
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    Next
  Else
    FiltroMoeda = "Moeda: Real"
  End If
  
  'Revisão
  If ChkUltRevisao Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
    Next
  ElseIf CboRevisao.Text <> "" Then
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
    For XLI_X = 1 To 12
        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
               " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
    Next
  End If
  
  If OptContabil.Value And OptSinteticoAnual.Value Then
    'SQL para relatório Anual Plano de Contas
'    XLT_SQL = _
'      "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(1) & ")) AS VALOR1, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(2) & ")) AS VALOR2, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(3) & ")) AS VALOR3, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(4) & ")) AS VALOR4, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(5) & ")) AS VALOR5, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'           " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'           "(" & XLT_CONDICAOORCano(6) & ")) AS VALOR6, "
'    XLT_SQL = XLT_SQL & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(7) & ")) AS VALOR7, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(8) & ")) AS VALOR8, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(9) & ")) AS VALOR9, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(10) & ")) AS VALOR10, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(11) & ")) AS VALOR11, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(12) & ")) AS VALOR12 " & _
'        "FROM  PlanoContas " & _
'        "WHERE (" & XLT_CONDICAOPC & ") " & _
'        "ORDER BY plco_cd_estruturado "
      XLT_SQL = _
            "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, "

      For XLI_X = 1 To CInt(MskMes.Text)
         If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                    " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                    "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_X)) & " "
        Else
            XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                    " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                    "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_X)) & ", "
        End If
      Next
      
      For XLI_X = CInt(MskMes.Text) + 1 To 12
         If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
         Else
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
         End If
      Next
      
      XLT_SQL = XLT_SQL & _
            "FROM  PlanoContas " & _
            "WHERE (" & XLT_CONDICAOPC & ") " & _
            "ORDER BY plco_cd_estruturado "
            
      FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual"
  ElseIf OptContabil.Value And OptMensal.Value Then
      'SQL para relatório mensal plano de contas
      XLT_SQL = _
      "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, " & _
         "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
             " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
             "(" & XLT_CONDICAOORC & ")) AS VALOR " & _
      "FROM  PlanoContas " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY plco_cd_estruturado "
    FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Mensal"
  ElseIf OptAlternativo.Value And OptSinteticoAnual.Value Then
    'SQL para relatório Anual Plano Alternativo
'    XLT_SQL = _
'      "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
'             "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
'             "itpd_tx_descricao AS plco_tx_DescContabil, " & _
'             "empr_cd_empresa, " & _
'             "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
'             "itpd_tx_tipo AS plco_tx_Tipo, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(1) & ")) AS VALOR1, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(2) & ")) AS VALOR2, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(3) & ")) AS VALOR3, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(4) & ")) AS VALOR4, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(5) & ")) AS VALOR5, " & _
'        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'          " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'          "(" & XLT_CONDICAOORCano(6) & ")) AS VALOR6, "
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(7) & ")) AS VALOR7, " & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(8) & ")) AS VALOR8, " & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(9) & ")) AS VALOR9, " & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(10) & ")) AS VALOR10, " & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(11) & ")) AS VALOR11, " & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
'        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
'        "(" & XLT_CONDICAOORCano(12) & ")) AS VALOR12 " & _
'      "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
'        "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
'      "WHERE (" & XLT_CONDICAOPC & ") " & _
'      "ORDER BY itpd_cd_estruturado "
'    FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual - Plano Alternativo"

'***************************************************************************
      XLT_SQL = _
          "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
                 "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
                 "itpd_tx_descricao AS plco_tx_DescContabil, " & _
                 "empr_cd_empresa, " & _
                 "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
                 "itpd_tx_tipo AS plco_tx_Tipo, "

      For XLI_X = 1 To CInt(MskMes.Text)
        If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & " "
        Else
            XLT_SQL = XLT_SQL & _
                "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
        End If
      Next
      
      For XLI_X = CInt(MskMes.Text) + 1 To 12
         If XLI_X = 12 Then
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
         Else
            XLT_SQL = XLT_SQL & _
                "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
         End If
      Next
      
      XLT_SQL = XLT_SQL & _
            "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
            "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
            "WHERE (" & XLT_CONDICAOPC & ") " & _
            "AND ItensPDiversos.pldi_cd_codigo = " & CboPAlternativo.BoundText & " " & _
            "ORDER BY itpd_cd_estruturado "
      FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual - Plano Alternativo"

  ElseIf OptAlternativo.Value And OptMensal.Value Then
    'SQL para relatório mensal plano alternativo
    XLT_SQL = _
      "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
             "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
             "itpd_tx_descricao AS plco_tx_DescContabil, " & _
             "empr_cd_empresa, " & _
             "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
             "itpd_tx_tipo AS plco_tx_Tipo, " & _
        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
          " WHERE " & XLT_CONSULTA & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
          "(" & XLT_CONDICAOORC & ")) AS VALOR " & _
      "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
        "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY itpd_cd_estruturado "
    FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Mensal"
  End If
  '******************************************************************************************
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  If OptMensal.Value Then
    XLB_TEMVALOR = False
    While (Not XGO_RSRELATORIO.EOF) And (Not XLB_TEMVALOR)
      If XGO_RSRELATORIO("VALOR").Value <> 0 Then XLB_TEMVALOR = True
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
  If OptMensal.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Mensal_FCaixa.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Anual_FCaixa.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    If OptAlternativo.Value Then
      .GetItemByName("FTipo").Text = Chr(34) + "PA" + Chr(34)
      .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    Else
      .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
End Sub


Public Sub SubUtilizarIndexador(ByVal FiltroMoeda As String)
'  Dim Sql As String
'  Dim ResCotacao As Object
'  Dim XTipoMoeda, XCodMoeda As String
'
'  'Checar se existe cotação para o período
'  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
'  If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
'    Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM cotacoes where ((month(Cotacoes.cota_dt_datacotacao)>= " _
'      & MskMes.Text & "and Year(Cotacoes.cota_dt_datacotacao)= " _
'      & MskAno.Text & " ) or (month(Cotacoes.cota_dt_datacotacao) <= " _
'      & MskMes.Text & " and Year(Cotacoes.cota_dt_datacotacao)= " _
'      & MskAno.Text & ")) and moed_cd_codmoeda = 48"
'  Else
'    If OptCaixa(0).Value = True Then 'Base Caixa
'      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
'        "ConsFINCustosBCaixa ON (cota_dt_datacotacao = dupl_dt_vencimento AND " & _
'        "dupl_tx_status <> 'R') OR (cota_dt_datacotacao = dupl_dt_pagrec AND " & _
'        "dupl_tx_status = 'R') WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
'    Else 'Base Competência
'      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
'        "ConsFINCustosCompetencia ON Cotacoes.cota_dt_datacotacao = " & _
'        "dbo.ConsFINCustosCompetencia.nofi_dt_entrada WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
'      SubQOpenRecordset ResCotacao, Sql, Estatico
'    End If
'    SubQOpenRecordset ResCotacao, Sql, Estatico
'    ResCotacao.MoveFirst
'    If Not ResCotacao.EOF Then
'      If ResCotacao!cota_dt_datacotacao Then
'        MsgBox "Não existe cotacao para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
'        FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
'        ResCotacao.Close
'        Exit Sub
'      End If
'    Else
'      MsgBox "Não existem registros para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
'      FrmRelOrcamentoFluxoCaixa.MousePointer = vbDefault
'      ResCotacao.Close
'      Exit Sub
'    End If
'  End If
'  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
'  XTipoMoeda = DatMoedas.Recordset.Fields("moed_tx_indexacao")
'  XCodMoeda = CboMoedas.BoundText
'  FiltroMoeda = "Indexador: " + CboMoedas.Text
End Sub

Private Sub CmdLimpar2_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr = ""
    MskPcr.PromptInclude = True
End Sub

Private Sub Form_Activate()
  Set Formulario = FrmRelOrcamentoFluxoCaixa
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelOrcamentoFluxoCaixa"
    
    subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamentoFluxoCaixa", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If
    'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico

    MskAno.Text = Format(Date, "YYYY")
    MskMes.Text = Format(Date, "MM")
    CboPAlternativo.Enabled = False
    
    '''''ANUAL''''''
    LblRevisao.Enabled = False
    ChkUltRevisao.Value = 1
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False
    MskMes.Text = 12
    ''''''''''''''''
    
    Set Formulario = FrmRelOrcamentoFluxoCaixa
    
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

Private Sub OptAlternativo_Click()
    CboPAlternativo.Enabled = True
End Sub

Private Sub OptContabil_Click()
    CboPAlternativo.Enabled = False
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




Private Sub TxtSldAnterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtSldAnterior_LostFocus()
    If IsNumeric(TxtSldAnterior.Text) Then
        TxtSldAnterior.Text = Format$(TxtSldAnterior.Text, "##,##0.00")
    Else
        TxtSldAnterior.Text = ""
    End If
End Sub
