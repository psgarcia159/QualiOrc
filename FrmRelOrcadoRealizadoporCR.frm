VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelOrcadoRealizadoporCR 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçado e Realizado por CR"
   ClientHeight    =   3225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8655
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   8655
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraVariacao 
      Caption         =   "Variação"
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
      Left            =   1980
      TabIndex        =   17
      Top             =   840
      Width           =   1860
      Begin VB.TextBox TxtAcimade 
         Height          =   330
         Left            =   900
         MaxLength       =   6
         TabIndex        =   19
         Top             =   315
         Width           =   690
      End
      Begin VB.Label LblPercentual 
         Caption         =   "%"
         Height          =   330
         Left            =   1620
         TabIndex        =   20
         Top             =   360
         Width           =   195
      End
      Begin VB.Label LblAcimade 
         Alignment       =   1  'Right Justify
         Caption         =   "Acima de:"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   135
         TabIndex        =   18
         Top             =   360
         Width           =   720
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6000
      TabIndex        =   8
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7350
      TabIndex        =   9
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   60
      TabIndex        =   14
      Top             =   1740
      Width           =   8550
      Begin MSMask.MaskEdBox MskConta 
         Height          =   330
         Left            =   1200
         TabIndex        =   6
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   330
         Left            =   8100
         TabIndex        =   7
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelOrcadoRealizadoporCR.frx":0000
         Picture         =   "FrmRelOrcadoRealizadoporCR.frx":0452
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmRelOrcadoRealizadoporCR.frx":0564
         Height          =   330
         Left            =   2070
         TabIndex        =   16
         Top             =   315
         Width           =   6000
         _ExtentX        =   10583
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
      Begin VB.Label LblContaContabil 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         Height          =   240
         Left            =   75
         TabIndex        =   15
         Top             =   360
         Width           =   1125
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   795
      Left            =   60
      TabIndex        =   11
      Top             =   840
      Width           =   1860
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   285
         TabIndex        =   3
         Top             =   300
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   63176707
         CurrentDate     =   37610
      End
   End
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   690
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   8535
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   660
         TabIndex        =   0
         Top             =   300
         Value           =   -1  'True
         Width           =   1425
      End
      Begin VB.OptionButton OptAlternativo 
         Caption         =   "Plano Alternativo :"
         Height          =   285
         Left            =   2520
         TabIndex        =   1
         Top             =   300
         Visible         =   0   'False
         Width           =   1665
      End
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelOrcadoRealizadoporCR.frx":057B
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         Top             =   255
         Visible         =   0   'False
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "pldi_tx_descricao"
         BoundColumn     =   "pldi_cd_codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin Threed.SSFrame FraMoeda 
      Height          =   795
      Left            =   3915
      TabIndex        =   12
      Top             =   840
      Width           =   4650
      _Version        =   65536
      _ExtentX        =   8202
      _ExtentY        =   1402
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
         Height          =   225
         Left            =   315
         TabIndex        =   4
         Top             =   360
         Value           =   1  'Checked
         Width           =   615
      End
      Begin MSDataListLib.DataCombo CboMoedas 
         Bindings        =   "FrmRelOrcadoRealizadoporCR.frx":0599
         Height          =   315
         Left            =   2265
         TabIndex        =   5
         Top             =   300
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
         Alignment       =   1  'Right Justify
         Caption         =   "Indexador:"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   1305
         TabIndex        =   13
         Top             =   360
         Width           =   900
      End
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   360
      Top             =   2820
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   0
      Top             =   2640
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
   Begin MSAdodcLib.Adodc DatPAlternativo 
      Height          =   330
      Left            =   2760
      Top             =   2640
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
End
Attribute VB_Name = "FrmRelOrcadoRealizadoporCR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPlanoContas.BoundText = MskConta.Text
      CboPlanoContas.SetFocus
      Exit Sub
    End If
    MskConta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub ChkReal_Click()
  If ChkReal.Value Then
    CboMoedas.Enabled = False
  Else
    CboMoedas.Enabled = True
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdLimpar2_Click()
  CboPlanoContas.Text = ""
  MskConta.PromptInclude = False
  MskConta = ""
  MskConta.PromptInclude = True
End Sub

Private Sub dtpPeriodo_LostFocus()
  dtpPeriodo.Value = CDate("01/" + CStr(Month(dtpPeriodo.Value)) + "/" + CStr(Year(dtpPeriodo.Value)))
End Sub

Private Sub Form_Load()
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
  dtpPeriodo.Value = "12" & "/" & Format(Date, "YYYY")

End Sub



Private Sub Mskconta_LostFocus()
  If MskConta.Text <> "" Then
    CboPlanoContas.BoundText = MskConta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskConta.SetFocus
    End If
  End If
End Sub

Private Sub OptAlternativo_Click()
  CboPAlternativo.Enabled = True
End Sub

Private Sub OptContabil_Click()
  CboPAlternativo.Enabled = False
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto  As String
  
  Dim XLT_SQL As String
  Dim XLT_SQL2 As String
  Dim XLT_CONSULTA_ORC As String, XLT_CONSULTA_CUS As String          'Consulta a ser usada para orçamento
  Dim XLT_CONDICAOORC As String, XLT_CONDICAOCUS As String            'Filtro para as sub-consultas de orçamento e custo
  Dim XLT_CONDICAOORC_ACUM As String, XLT_CONDICAOCUS_ACUM As String  'Filtro para as sub-consultas de orçamento e custo acumulados
  Dim XLT_CONDICAOPC As String
  Dim XLT_CONDICAOPCRc As String, XLT_CONDICAOPCRd As String, XLT_CONDICAOPCR As String 'Filtro de centro de custo para as sub-consultas
  Dim XLT_ChaveRelatorio As String
  Dim XLT_SQL_INSTABORCADO As String
  Dim XLT_SQL_INSTabOrcadoAnt As String
  Dim XLT_SQL_INSTabRealizadoC As String
  Dim XLT_SQL_INSTabRealizadoD As String
  Dim XLT_SQL_INSTabRealizadoAntC As String
  Dim XLT_SQL_INSTabRealizadoAntD As String
  Dim XLT_SQL_DELTabTemp As String
  
  XLT_ChaveRelatorio = Format(Date + Time, "yyyymmddhhnnss") ' Incluir o nome da maquina do usuário
  
  Me.MousePointer = vbHourglass
  FiltroPeriodo = "Período: Geral"
  FiltroMoeda = "Moeda: Real"
  FiltroCCusto = "ContaContábil: Geral"

'  'Verificações
'  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
'    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
'    CboPAlternativo.SetFocus
'    Me.MousePointer = vbDefault
'    Exit Sub
'  End If
  
  If ChkReal.Value And OptContabil.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoCR"
      XLT_CONSULTA_ORC = "ConsORCOrcamentoPC"
  ElseIf (Not ChkReal.Value) And OptContabil.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoPCM"
      XLT_CONSULTA_ORC = "ConsORCOrcamentoPCM"
  ElseIf (ChkReal.Value) And OptAlternativo.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoPA"
      XLT_CONSULTA_ORC = "ConsORCOrcamentoPA"
  ElseIf (Not ChkReal.Value) And OptAlternativo.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoPAM"
      XLT_CONSULTA_ORC = "ConsORCOrcamentoPAM"
  End If
  
  XLT_SQL = ""
  XLT_CONDICAOPC = "empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOORC = XLT_CONSULTA_ORC & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOCUS = XLT_CONSULTA_CUS & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOORC_ACUM = XLT_CONSULTA_ORC & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOCUS_ACUM = XLT_CONSULTA_CUS & ".empr_cd_empresa = " & CStr(PCodEmpresa)
  XLT_CONDICAOPCRc = " AND (" & XLT_CONSULTA_CUS & ".NatCredito = 3 OR " & XLT_CONSULTA_CUS & ".NatCredito = 4)"
  XLT_CONDICAOPCRd = " AND (" & XLT_CONSULTA_CUS & ".NatDebito = 3 OR " & XLT_CONSULTA_CUS & ".NatDebito = 4)"

  'Período
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & _
    XLT_CONSULTA_ORC & ".orca_nr_mes = " & Month(dtpPeriodo.Value) & _
    " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano = " & Year(dtpPeriodo.Value)
  XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & _
    XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & _
    " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd)
  'Periodo Acumulado
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & _
    XLT_CONSULTA_ORC & ".orca_nr_mes <= " & Month(dtpPeriodo.Value) & _
    " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano = " & Year(dtpPeriodo.Value)
  XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & _
    XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd) & _
    " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd)
  FiltroPeriodo = "Período: " & FunMesExtenso(Month(dtpPeriodo.Value)) & " de " & Year(dtpPeriodo.Value)
  
  'Conta Contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    'Orcamento
    XLT_CONDICAOPCR = " AND " & XLT_CONSULTA_ORC & ".plco_cd_EstrutSM LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
    'Custo
    XLT_CONDICAOPCRc = XLT_CONDICAOPCRc & " AND " & XLT_CONSULTA_CUS & ".CodContaEstSMCredito LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
    XLT_CONDICAOPCRd = XLT_CONDICAOPCRd & " AND " & XLT_CONSULTA_CUS & ".CodContaEstSMDebito LIKE '" & DatConta.Recordset.Fields("plco_cd_EstrutSM") & "%'"
    FiltroCCusto = "Conta Contábil: " + DatConta.Recordset.Fields("plco_cd_estruturado") + _
      " - " + DatConta.Recordset.Fields("plco_tx_desccontabil")
  End If
  
'  'Moeda
'  If CboMoedas.Text <> "" Then
'    'Orcamento
'    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
'    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
'    'Custo
'    XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
'    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
'    FiltroMoeda = "Moeda: " + CboMoedas.Text
'  End If

  'Revisão
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"

  'Montando a consulta
  'Neste relatório plco_cd_EstrutSM equivale a cere_cd_EstrutSM, para não precisar criar outra tabela ou outro campo só para este fim.
  'If OptContabil.Value Then
    XLT_SQL2 = "SELECT cere_cd_Estruturado, cere_cd_UltNivel, cere_tx_Descricao, empr_cd_Empresa, cere_cd_EstrutSM, cere_tx_tipo, "
    XLT_SQL = "SELECT '" & XLT_ChaveRelatorio & "', cere_cd_EstrutSM, "
    'Valor Orçado do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_ORCADO, "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_ORCADO),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_ORCADO, "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_ORCADO),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_ORCADO, "
    End If
    'Valor Realizado (Crédito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_REA_CRE, "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_CRE),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_CRE, "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_CRE),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_CRE, "
    End If
    'Valor Realizado (Débito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_REA_DEB, "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_DEB),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_DEB, "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_DEB),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_DEB, "
    End If
    'Valor Orçado Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_ORCADO_ANT, "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_ORCADO_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_ORCADO_ANT, "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_ORCADO_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_ORCADO_ANT, "
    End If
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_REA_CRE_ANT, "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_CRE_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_CRE_ANT, "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_CRE_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_CRE_ANT, "
    End If
    'Valor Realizado (Débito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM)" & _
        ") AS VL_REA_DEB_ANT "
    If TxtAcimade.Text = "" Then
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_DEB_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_DEB_ANT "
    Else
        XLT_SQL2 = XLT_SQL2 & _
            "(SELECT  isnull(SUM(VL_REA_DEB_ANT),0) FROM TAB_TMP_ORCADO_REALIZADO2 " & _
            " WHERE ((VL_REA_CRE - VL_REA_DEB)/(case VL_ORCADO when 0 then 1 else VL_ORCADO END) * 100) > " & FunTrataFloat(TxtAcimade.Text) & " " & _
            " AND CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
            " plco_cd_EstrutSM LIKE (CentroResultados.cere_cd_EstrutSM + '%')" & _
            ") AS VL_REA_DEB_ANT "
    End If
    'Filtro da Consulta Principal
    XLT_SQL = XLT_SQL & _
      "FROM  CentroResultados " & _
      "WHERE (" & XLT_CONDICAOPC & ") AND cere_tx_tipo = 'A'" & _
      "ORDER BY cere_cd_estruturado "
      
    XLT_SQL2 = XLT_SQL2 & _
      "FROM  CentroResultados " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY cere_cd_estruturado "
      
    'Monta os SQL de INSERT na tabela temporaria
    'Valor Orçado do Mês
    XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR & _
                            " GROUP BY cere_cd_EstrutSM"

    'Valor Realizado (Crédito) do Mês
    XLT_SQL_INSTabRealizadoC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & _
                            " GROUP BY cere_cd_EstrutSM"

    'Valor Realizado (Débito) do Mês
    XLT_SQL_INSTabRealizadoD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & _
                            " GROUP BY cere_cd_EstrutSM"


    'Valor Orçado Acumulado
    XLT_SQL_INSTabOrcadoAnt = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO_ANT' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY cere_cd_EstrutSM"
    
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL_INSTabRealizadoAntC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE_ANT' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & _
                            " GROUP BY cere_cd_EstrutSM"
    
    'Valor Realizado (Débito) Acumulado
    XLT_SQL_INSTabRealizadoAntD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB_ANT' AS TIPO, " & _
                            " cere_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & _
                            " GROUP BY cere_cd_EstrutSM"

'  Else
'    XLT_SQL = _
'      "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
'             "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
'             "itpd_tx_descricao AS plco_tx_DescContabil, " & _
'             "empr_cd_empresa, " & _
'             "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
'             "itpd_tx_tipo AS plco_tx_Tipo, "
'
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_ORCADO' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_ORCADO, " & _
'      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_CRE' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_CRE, " & _
'      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_DEB' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_DEB, "
'
'    XLT_SQL = XLT_SQL & _
'      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_ORCADO_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_ORCADO_ANT, " & _
'      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_CRE_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_CRE_ANT, " & _
'      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
'        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
'        " TIPO = 'VL_REA_DEB_ANT' AND " & _
'        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_DEB_ANT "
'
'    XLT_SQL = XLT_SQL & _
'      "FROM  ItensPDiversos LEFT OUTER JOIN PlanosDiversos ON ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo " & _
'      "WHERE empr_cd_empresa = 1 AND PlanosDiversos.pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'      "ORDER BY itpd_cd_estruturado"
'
'    'Monta os SQL de INSERT na tabela temporaria
'    'Valor Orçado do Mês
'    XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_ORCADO' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " isnull(SUM(VALOR),0) AS VALOR, " & _
'                            " 0 AS CREDITO, " & _
'                            " 0 AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_ORC & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOORC & XLT_CONDICAOPCR & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'    'Valor Realizado (Crédito) do Mês
'    XLT_SQL_INSTabRealizadoC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_REA_CRE' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " 0 AS VALOR, " & _
'                            " isnull(SUM(Credito),0) AS CREDITO, " & _
'                            " 0 AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_CUS & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'    'Valor Realizado (Débito) do Mês
'    XLT_SQL_INSTabRealizadoD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_REA_DEB' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " 0 AS VALOR, " & _
'                            " 0 AS CREDITO, " & _
'                            " isnull(SUM(Debito),0) AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_CUS & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'    'Valor Orçado Acumulado
'    XLT_SQL_INSTabOrcadoAnt = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_ORCADO_ANT' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " isnull(SUM(VALOR),0) AS VALOR, " & _
'                            " 0 AS CREDITO, " & _
'                            " 0 AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_ORC & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'    'Valor Realizado (Crédito) Acumulado
'    XLT_SQL_INSTabRealizadoAntC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_REA_CRE_ANT' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " 0 AS VALOR, " & _
'                            " isnull(SUM(Credito),0) AS CREDITO, " & _
'                            " 0 AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_CUS & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'    'Valor Realizado (Débito) Acumulado
'    XLT_SQL_INSTabRealizadoAntD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
'                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
'                            " 'VL_REA_DEB_ANT' AS TIPO, " & _
'                            " itpd_cd_EstrutSM, " & _
'                            " 0 AS VALOR, " & _
'                            " 0 AS CREDITO, " & _
'                            " isnull(SUM(Debito),0) AS DEBITO " & _
'                            " FROM " & XLT_CONSULTA_CUS & _
'                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
'                            " AND " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & _
'                            " GROUP BY itpd_cd_EstrutSM"
'
'  End If

  'Monta o SQL de DELETE da tabela temporária
  XLT_SQL_DELTabTemp = "DELETE FROM TAB_TMP_ORCADO_REALIZADO WHERE CHAVE = '" & XLT_ChaveRelatorio & "'"
  
  ' Popula a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO
  ConexaoRelatorio.Execute XLT_SQL_INSTabOrcadoAnt
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoD
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntD
  
  ConexaoRelatorio.Execute " INSERT INTO TAB_TMP_ORCADO_REALIZADO2 " & XLT_SQL & ""
                            
  '****************************************************
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL2)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOrcadoRealizadoCR.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    If OptAlternativo.Value Then
      .GetItemByName("FTipo").Text = Chr(34) + "PA" + Chr(34)
      .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    Else
      .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
    End If
    If TxtAcimade.Text <> "" Then
        .GetItemByName("Variacao").Text = Chr(34) + "Variação acima de: " + TxtAcimade.Text + " %" + Chr(34)
    End If
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  ' Limpa a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp

  Me.MousePointer = vbDefault
End Sub

Private Sub TxtAcimade_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtAcimade_LostFocus()
    If IsNumeric(TxtAcimade.Text) Then
        TxtAcimade.Text = Format$(TxtAcimade.Text, "##,##0.00")
    Else
        TxtAcimade.Text = ""
    End If
End Sub

