VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCustosRateio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Demonstrativo de Custo com Rateio"
   ClientHeight    =   3615
   ClientLeft      =   1500
   ClientTop       =   2055
   ClientWidth     =   5805
   Icon            =   "FrmRelCustosRateio.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3615
   ScaleWidth      =   5805
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   135
      Top             =   3015
      Visible         =   0   'False
      Width           =   2070
      _ExtentX        =   3651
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
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   1125
      Top             =   3015
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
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
      Caption         =   "DatIdentificador"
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
      Height          =   1950
      Left            =   45
      TabIndex        =   8
      Top             =   1035
      Width           =   5715
      Begin Threed.SSFrame FraMoeda 
         Height          =   750
         Left            =   315
         TabIndex        =   9
         Top             =   900
         Width           =   5055
         _Version        =   65536
         _ExtentX        =   8916
         _ExtentY        =   1323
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
            Left            =   495
            TabIndex        =   3
            Top             =   330
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelCustosRateio.frx":2AFA
            Height          =   315
            Left            =   2520
            TabIndex        =   4
            Top             =   255
            Width           =   2130
            _ExtentX        =   3757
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
            Left            =   1665
            TabIndex        =   10
            Top             =   300
            Width           =   900
         End
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelCustosRateio.frx":2B12
         Height          =   315
         Left            =   1410
         TabIndex        =   2
         Top             =   375
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   4935
         TabIndex        =   7
         Top             =   375
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustosRateio.frx":2B31
         Picture         =   "FrmRelCustosRateio.frx":2F83
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   330
         TabIndex        =   11
         Top             =   420
         Width           =   1005
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4530
      TabIndex        =   6
      Top             =   3180
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   3225
      TabIndex        =   5
      Top             =   3180
      Width           =   1215
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Vencimento/Pagamento):"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   45
      TabIndex        =   12
      Top             =   180
      Width           =   5700
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1095
         TabIndex        =   0
         Top             =   300
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   51183619
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3330
         TabIndex        =   1
         Top             =   300
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   51183619
         CurrentDate     =   37460
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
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
         Left            =   495
         TabIndex        =   14
         Top             =   345
         Width           =   540
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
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
         Left            =   2925
         TabIndex        =   13
         Top             =   345
         Width           =   375
      End
   End
End
Attribute VB_Name = "FrmRelCustosRateio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit














Private Sub ChkReal_Click()
  If ChkReal.Value = 0 Then
    CboMoedas.Enabled = True
  Else
    CboMoedas.Enabled = False
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub




Private Sub CmdLimparIdentif_Click()
  CboIdentificador.BoundText = 0
  CboIdentificador.Text = ""
End Sub

Private Sub Form_Activate()
  Set Formulario = FrmRelCustosRateio
End Sub

Private Sub Form_Load()
  Set Formulario = Me
'    subManutencaoJanelasAtivas "I", "FrmRelCustosRateio"
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
  
  dtpInicio.Value = "01" & "/" & Month(Now) & "/" & Year(Now)
  dtpFim.Value = DateAdd("m", 1, dtpInicio.Value) - 1
End Sub

Private Sub CmdImprimir_Click()
  FrmRelCustosRateio.MousePointer = vbHourglass
   
  On Error GoTo Erro
  
  
  funRelRateio
  FrmRelCustosRateio.MousePointer = vbDefault
  Exit Sub

Erro:
  MsgBox "Ocorreu o seguinte erro:" & Chr(13) & Err.Number & " - " & Err.Description, vbCritical, "Erro na impressão"
  FrmRelCustosRateio.MousePointer = vbDefault
  Resume Next
End Sub


Private Function funRelRateio() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Format(dtpInicio.Value, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(2).Value = Format(dtpFim.Value, "dd/MM/yyyy")
  XLT_FiltroPeriodo = "De " & Format(dtpInicio.Value, "dd/MM/yyyy") & " até " & Format(dtpFim.Value, "dd/MM/yyyy")
    
  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(3).Value = CboIdentificador.BoundText
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(3).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(4).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(4).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelRateio = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Rateio.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelRateio = True
End Function


