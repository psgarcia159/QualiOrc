VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelOrcadoRealizado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçado e Realizado"
   ClientHeight    =   5685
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5685
   ScaleWidth      =   8655
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame6 
      Height          =   615
      Left            =   60
      TabIndex        =   28
      Top             =   4320
      Width           =   3255
      Begin VB.CheckBox chkAtivoPassivo 
         Caption         =   "Considerar Conta Ativo e Passivo"
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   240
         Width           =   2895
      End
   End
   Begin VB.Frame Frame5 
      Height          =   735
      Left            =   3420
      TabIndex        =   26
      Top             =   3480
      Width           =   5175
      Begin VB.CheckBox ChkAcumuladoAnoPeriodo 
         Caption         =   "Apresentar valor orçado x realizado acumulado (ano)"
         Height          =   375
         Left            =   480
         TabIndex        =   27
         Top             =   240
         Width           =   4455
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Tipo:"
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
      TabIndex        =   23
      Top             =   3480
      Width           =   3255
      Begin VB.OptionButton OptAnalitico 
         Caption         =   "Analítico"
         Height          =   195
         Left            =   720
         TabIndex        =   25
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton OptSintetico 
         Caption         =   "Sintético"
         Height          =   255
         Left            =   2160
         TabIndex        =   24
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Height          =   735
      Left            =   3420
      TabIndex        =   20
      Top             =   2700
      Width           =   5175
      Begin VB.CheckBox chkIncluirRateio 
         Caption         =   "Incluir Rateio"
         Enabled         =   0   'False
         Height          =   195
         Left            =   3120
         TabIndex        =   22
         Top             =   360
         Width           =   1335
      End
      Begin VB.CheckBox ChkResultado 
         Caption         =   "Apresentar Resultado"
         Height          =   255
         Left            =   480
         TabIndex        =   21
         Top             =   360
         Width           =   2295
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Variação:"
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
      TabIndex        =   17
      Top             =   2700
      Width           =   3255
      Begin VB.OptionButton optValor 
         Caption         =   "Valor"
         Height          =   255
         Left            =   2160
         TabIndex        =   19
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton optPercentual 
         Caption         =   "Percentual"
         Height          =   195
         Left            =   720
         TabIndex        =   18
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6100
      TabIndex        =   9
      Top             =   4635
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7380
      TabIndex        =   10
      Top             =   4635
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
      TabIndex        =   15
      Top             =   1740
      Width           =   8550
      Begin MSMask.MaskEdBox MskPcr 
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
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelOrcadoRealizado.frx":0000
         Height          =   330
         Left            =   2085
         TabIndex        =   7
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
         TabIndex        =   8
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelOrcadoRealizado.frx":0015
         Picture         =   "FrmRelOrcadoRealizado.frx":0467
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         Height          =   240
         Left            =   75
         TabIndex        =   16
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
      TabIndex        =   12
      Top             =   840
      Width           =   3255
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   960
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   117964803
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
      TabIndex        =   11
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
         Width           =   1665
      End
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelOrcadoRealizado.frx":0579
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         Top             =   255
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
      Left            =   3420
      TabIndex        =   13
      Top             =   840
      Width           =   5190
      _Version        =   65536
      _ExtentX        =   9155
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
         Left            =   540
         TabIndex        =   4
         Top             =   360
         Value           =   1  'Checked
         Width           =   615
      End
      Begin MSDataListLib.DataCombo CboMoedas 
         Bindings        =   "FrmRelOrcadoRealizado.frx":0597
         Height          =   315
         Left            =   2580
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
         Left            =   1620
         TabIndex        =   14
         Top             =   360
         Width           =   900
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2280
      Top             =   5160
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
      Left            =   120
      Top             =   5160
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
      Left            =   4800
      Top             =   5160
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
Attribute VB_Name = "FrmRelOrcadoRealizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPcr_Click(Area As Integer)
    'Henrique Lima - 01/04/09 - Ajustes na máscara
  If CboPcr.Text <> "" Then
    MskPCR.Mask = ""
    MskPCR.Text = ""

    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    MskPCR.Text = CboPcr.BoundText
    MskPCR.Mask = Left(pPCRmascara, Len(CboPcr.BoundText))
    If ChkResultado.Value And OptContabil.Value And CboPcr.Text <> "" Then
        chkIncluirRateio.Enabled = True
    Else
        chkIncluirRateio.Value = 0
        chkIncluirRateio.Enabled = False
    End If
   Else
     chkIncluirRateio.Enabled = False
  End If
End Sub




Private Sub ChkReal_Click()
  If ChkReal.Value Then
    CboMoedas.Enabled = False
  Else
    CboMoedas.Enabled = True
  End If
End Sub

Private Sub ChkResultado_Click()

    If ChkResultado.Value And OptContabil.Value And CboPcr.Text <> "" Then
        chkIncluirRateio.Enabled = True
    Else
        chkIncluirRateio.Value = 0
        chkIncluirRateio.Enabled = False
    End If

End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimirANTIGO_Click()
  Dim FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto  As String
  
  Dim XLT_SQL As String
  Dim XLT_CONSULTA_ORC As String, XLT_CONSULTA_CUS As String          'Consulta a ser usada para orçamento
  Dim XLT_CONDICAOORC As String, XLT_CONDICAOCUS As String            'Filtro para as sub-consultas de orçamento e custo
  Dim XLT_CONDICAOORC_ACUM As String, XLT_CONDICAOCUS_ACUM As String  'Filtro para as sub-consultas de orçamento e custo acumulados
  Dim XLT_CONDICAOPC As String
  Dim XLT_CONDICAOPCRc As String, XLT_CONDICAOPCRd As String, XLT_CONDICAOPCR As String 'Filtro de centro de custo para as sub-consultas
    
  Me.MousePointer = vbHourglass
  FiltroPeriodo = "Período: Geral"
  FiltroMoeda = "Moeda: Real"
  FiltroCCusto = "Centro de Custo: Geral"

  'Verificações
  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
    CboPAlternativo.SetFocus
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  If ChkReal.Value And OptContabil.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoPC"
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
  XLT_CONDICAOPCRc = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"
  XLT_CONDICAOPCRd = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"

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
  
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    'Orcamento
    XLT_CONDICAOPCR = " AND " & XLT_CONSULTA_ORC & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
'    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    'Custo
    XLT_CONDICAOPCRc = XLT_CONDICAOPCRc & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMCredito LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    XLT_CONDICAOPCRd = XLT_CONDICAOPCRd & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMDebito LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  
  'Moeda
  If CboMoedas.Text <> "" Then
    'Orcamento
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    'Custo
    XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    FiltroMoeda = "Moeda: " + CboMoedas.Text
  End If

  'Revisão
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"

  'Montando a consulta
  If OptContabil.Value Then
    XLT_SQL = "SELECT plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, "
    'Valor Orçado do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA_ORC & _
        " WHERE " & XLT_CONSULTA_ORC & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOORC & XLT_CONDICAOPCR & ")) AS VL_ORCADO, "
    'Valor Realizado (Crédito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".plco_cd_estrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & ")) AS VL_REA_CRE, "
    'Valor Realizado (Débito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".plco_cd_estrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & ")) AS VL_REA_DEB, "
    'Valor Orçado Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA_ORC & _
        " WHERE " & XLT_CONSULTA_ORC & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & ")) AS VL_ORCADO_ANT, "
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".plco_cd_estrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & ")) AS VL_REA_CRE_ANT, "
    'Valor Realizado (Débito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".plco_cd_estrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & ")) AS VL_REA_DEB_ANT "
    'Filtro da Consulta Principal
    XLT_SQL = XLT_SQL & _
      "FROM  PlanoContas " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY plco_cd_estruturado "
  Else
    XLT_SQL = _
      "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
             "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
             "itpd_tx_descricao AS plco_tx_DescContabil, " & _
             "empr_cd_empresa, " & _
             "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
             "itpd_tx_tipo AS plco_tx_Tipo, "
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA_ORC & _
        " WHERE " & XLT_CONSULTA_ORC & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_ORC & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOORC & XLT_CONDICAOPCR & ")) AS VL_ORCADO, " & _
      "(SELECT  isnull(SUM(Credito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_CUS & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & ")) AS VL_REA_CRE, " & _
      "(SELECT  isnull(SUM(Debito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_CUS & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & ")) AS VL_REA_DEB, " & _
      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA_ORC & _
        " WHERE " & XLT_CONSULTA_ORC & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_ORC & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & ")) AS VL_ORCADO_ANT, " & _
      "(SELECT  isnull(SUM(Credito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_CUS & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & ")) AS VL_REA_CRE_ANT, " & _
      "(SELECT  isnull(SUM(Debito),0) FROM " & XLT_CONSULTA_CUS & _
        " WHERE " & XLT_CONSULTA_CUS & ".pldi_cd_codigo=" & CboPAlternativo.BoundText & " AND " & XLT_CONSULTA_CUS & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
        "(" & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & ")) AS VL_REA_DEB_ANT "
    XLT_SQL = XLT_SQL & _
      "FROM  ItensPDiversos LEFT OUTER JOIN PlanosDiversos ON ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo " & _
      "WHERE empr_cd_empresa = 1 AND PlanosDiversos.pldi_cd_codigo=" & CboPAlternativo.BoundText & _
      "ORDER BY itpd_cd_estruturado"
  End If

  '****************************************************
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOrcadoRealizado.rpt")
  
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
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimpar2_Click()
  CboPcr.Text = ""
  MskPCR.PromptInclude = False
  MskPCR = ""
  MskPCR.PromptInclude = True
  
  chkIncluirRateio.Value = 0
  chkIncluirRateio.Enabled = False
  
End Sub

Private Sub dtpPeriodo_LostFocus()
  dtpPeriodo.Value = CDate("01/" + CStr(Month(dtpPeriodo.Value)) + "/" + CStr(Year(dtpPeriodo.Value)))
End Sub







Private Function funRelRateio(CodigoEstruturado As String) As Double
  Dim XLO_COMANDO As New ADODB.Command
  Dim XLO_RS As ADODB.Recordset
  
  Dim XLD_INICIO As Date
  Dim XLD_FIM As Date
  
  XLD_INICIO = dtpPeriodo.Value
  XLD_FIM = DateAdd("d", -1, DateAdd("m", 1, XLD_INICIO))
  
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Format(XLD_INICIO, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(2).Value = Format(XLD_FIM, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(3).Value = ""
  
  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(4).Value = CboMoedas.BoundText
  Else
    XLO_COMANDO.Parameters(4).Value = 0
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XLO_RS = XLO_COMANDO.Execute
  
  While Not XLO_RS.EOF
    
    If (XLO_RS!CodEstruturado = CodigoEstruturado) Then
        funRelRateio = XLO_RS!ValorRateado
        XLO_RS.MoveLast
    End If
    XLO_RS.MoveNext
  Wend
End Function

Private Function funRelRateioAcumulado(CodigoEstruturado As String) As Double
  Dim XLO_COMANDO As New ADODB.Command
  Dim XLO_RS As ADODB.Recordset
  
  Dim XLD_INICIO As Date
  Dim XLD_FIM As Date
  
  XLD_INICIO = "01/01/" & CStr(Year(dtpPeriodo.Value))
  XLD_FIM = DateAdd("d", -1, DateAdd("m", 1, dtpPeriodo.Value))
  
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosRateio"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Format(XLD_INICIO, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(2).Value = Format(XLD_FIM, "dd/MM/yyyy")
  XLO_COMANDO.Parameters(3).Value = ""
  
  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(4).Value = CboMoedas.BoundText
  Else
    XLO_COMANDO.Parameters(4).Value = 0
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XLO_RS = XLO_COMANDO.Execute
  
  While Not XLO_RS.EOF
    
    If (XLO_RS!CodEstruturado = CodigoEstruturado) Then
        funRelRateioAcumulado = XLO_RS!ValorRateado
        XLO_RS.MoveLast
    End If
    XLO_RS.MoveNext
  Wend
End Function


Private Sub Form_Load()
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamento", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If
    'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
    dtpPeriodo.Value = "12" & "/" & Format(Date, "YYYY")
     chkIncluirRateio.Enabled = False
    chkAtivoPassivo.Value = Checked
    
End Sub

Private Sub MskPcr_GotFocus()
    'Henrique Lima - 01/04/09 - Ajustes na máscara
    MskPCR.Mask = ""
    If (Len(CboPcr.BoundText) <> 0) Then
        MskPCR.Text = CboPcr.BoundText + Space(Len(pPCRmascara) - Len(CboPcr.BoundText))
    End If
End Sub

Private Sub MskPcr_LostFocus()
  'Henrique Lima - 20/04/09 - Ajustes na máscara
  MskPCR.PromptInclude = False
  If Trim(MskPCR.Text) <> "" Then
    MskPCR.Mask = Left(pPCRmascara, Len(Trim(MskPCR.Text)) + 1)
    MskPCR.PromptInclude = True
    CboPcr.BoundText = Trim(MskPCR.Text)
    If CboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If MskPCR.Visible = True Then MskPCR.SetFocus
    End If
    If ChkResultado.Value And OptContabil.Value And CboPcr.Text <> "" Then
        chkIncluirRateio.Enabled = True
    Else
        chkIncluirRateio.Value = 0
        chkIncluirRateio.Enabled = False
    End If
  Else
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    chkIncluirRateio.Value = 0
    chkIncluirRateio.Enabled = False
  End If
  MskPCR.PromptInclude = True
End Sub

Private Sub OptAlternativo_Click()
  CboPAlternativo.Enabled = True
  chkIncluirRateio.Value = 0
  chkIncluirRateio.Enabled = False
End Sub

Private Sub OptContabil_Click()
  CboPAlternativo.Enabled = False
  chkIncluirRateio.Enabled = True
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo As String, FiltroMoeda As String, FiltroCCusto  As String
  
  Dim XLT_SQL As String
  Dim XLT_CONSULTA_ORC As String, XLT_CONSULTA_CUS As String          'Consulta a ser usada para orçamento
  Dim XLT_CONDICAOORC As String, XLT_CONDICAOCUS As String            'Filtro para as sub-consultas de orçamento e custo
  Dim XLT_CONDICAOORC_ACUM As String, XLT_CONDICAOCUS_ACUM As String  'Filtro para as sub-consultas de orçamento e custo acumulados
    
Dim XLT_SQL_INSTABORCADO_ADM_ANT As String
Dim XLT_SQL_INSTABORCADO_ADM_MES As String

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
  FiltroCCusto = "Centro de Custo: Geral"

  'Verificações
  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
    CboPAlternativo.SetFocus
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  If ChkReal.Value And OptContabil.Value Then
      XLT_CONSULTA_CUS = "ConsORCLancamentoPC"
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
    If chkAtivoPassivo.Value = Unchecked Then
      XLT_CONDICAOPCRc = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"
      XLT_CONDICAOPCRd = " AND (" & XLT_CONSULTA_CUS & ".natu_cd_natureza = 3 OR " & XLT_CONSULTA_CUS & ".natu_cd_natureza = 4)"
    End If
  
  
  'Período
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".orca_nr_mes = " & Month(dtpPeriodo.Value) & " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano = " & Year(dtpPeriodo.Value)
  XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData(dtpPeriodo.Value, NomeSgbd) & " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd)
  'Periodo Acumulado
  'XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".orca_nr_mes <= " & Month(dtpPeriodo.Value) & " AND " & XLT_CONSULTA_ORC & ".orca_nr_ano <= " & Year(dtpPeriodo.Value)
  'XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND CONVERT(DATETIME, CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_mes) + '/01/' + CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_ano)) < " & FunNuloData(DateAdd("d", -1, DateAdd("m", 1, dtpPeriodo.Value)), NomeSgbd)
  If ChkAcumuladoAnoPeriodo.Value = False Then
    
    'Orçado
    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND CONVERT(DATETIME, CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_mes) + '/01/' + CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_ano)) < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd)
    
    'Relizado
    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd) '& " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd)
  
  Else
    'Orçado
    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND CONVERT(DATETIME, CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_mes) + '/01/' + CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_ano)) >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd) & " "
    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND CONVERT(DATETIME, CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_mes) + '/01/' + CONVERT(VARCHAR, " & XLT_CONSULTA_ORC & ".orca_nr_ano)) < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd)
    
    'Realizado
    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd) '& " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd)
    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data < " & FunNuloData(DateAdd("m", 1, dtpPeriodo.Value), NomeSgbd) '& " AND " & XLT_CONSULTA_CUS & ".lanc_dt_data >= " & FunNuloData("01/01/" & Year(dtpPeriodo.Value), NomeSgbd)
  End If
  
  FiltroPeriodo = "Período: " & FunMesExtenso(Month(dtpPeriodo.Value)) & " de " & Year(dtpPeriodo.Value)
  
  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    'Orcamento
    XLT_CONDICAOPCR = " AND " & XLT_CONSULTA_ORC & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
'    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    'Custo
    XLT_CONDICAOPCRc = XLT_CONDICAOPCRc & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMCredito LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    XLT_CONDICAOPCRd = XLT_CONDICAOPCRd & " AND " & XLT_CONSULTA_CUS & ".CodPCREstSMDebito LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
  End If
  
  'Moeda
  If CboMoedas.Text <> "" Then
    'Orcamento
    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    'Custo
    XLT_CONDICAOCUS = XLT_CONDICAOCUS & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    XLT_CONDICAOCUS_ACUM = XLT_CONDICAOCUS_ACUM & " AND " & XLT_CONSULTA_CUS & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
    FiltroMoeda = "Moeda: " + CboMoedas.Text
  End If

  'Revisão
  XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"
  XLT_CONDICAOORC_ACUM = XLT_CONDICAOORC_ACUM & " AND " & XLT_CONSULTA_ORC & ".orca_tx_UltRevisao = 'S'"

  'Montando a consulta
  If OptContabil.Value Then
    XLT_SQL = "SELECT plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, "
    'Valor Orçado do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_ORCADO, "
    'Valor Realizado (Crédito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_CRE, "
    'Valor Realizado (Débito) do Mês
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_DEB, "
    'Valor Orçado Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_ORCADO_ANT, "
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_CRE_ANT, "
    'Valor Realizado (Débito) Acumulado
    
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
        ") AS VL_REA_DEB_ANT, "
      XLT_SQL = XLT_SQL & _
      "(SELECT  SUM(Administracao) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_ANT' " & _
        ") AS VL_ORCADM_ANT, "
        XLT_SQL = XLT_SQL & _
    "(SELECT  TOP 1 Administracao FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_MES' " & _
        ") AS VL_ORCADM_MES "
    'Filtro da Consulta Principal
    XLT_SQL = XLT_SQL & _
      "FROM  PlanoContas " & _
      "WHERE (" & XLT_CONDICAOPC & ") " & _
      "ORDER BY plco_cd_estruturado "
      
    'Monta os SQL de INSERT na tabela temporaria
    'Valor Orçado do Mês
    XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR & _
                            " GROUP BY plco_cd_EstrutSM"

   XLT_SQL_INSTABORCADO_ADM_MES = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT TOP 1 '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_MES' AS TIPO, " & _
                            " NULL AS plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " orca_vl_administracao AS Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR
                            
    'Valor Realizado (Crédito) do Mês
    XLT_SQL_INSTabRealizadoC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & _
                            " GROUP BY plco_cd_EstrutSM"

    'Valor Realizado (Débito) do Mês
    XLT_SQL_INSTabRealizadoD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & _
                            " GROUP BY plco_cd_EstrutSM"


    'Valor Orçado Acumulado
    XLT_SQL_INSTabOrcadoAnt = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY plco_cd_EstrutSM"
                            
    XLT_SQL_INSTABORCADO_ADM_ANT = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_ANT' AS TIPO, " & _
                            " CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_mes) plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " SUM(DISTINCT orca_vl_administracao) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY CONVERT(VARCHAR, ConsORCOrcamentoPC.orca_nr_mes)"
                            
    
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL_INSTabRealizadoAntC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & _
                            " GROUP BY plco_cd_EstrutSM"
    
    'Valor Realizado (Débito) Acumulado
    XLT_SQL_INSTabRealizadoAntD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB_ANT' AS TIPO, " & _
                            " plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & _
                            " GROUP BY plco_cd_EstrutSM"

  Else
    XLT_SQL = _
      "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
             "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
             "itpd_tx_descricao AS plco_tx_DescContabil, " & _
             "empr_cd_empresa, " & _
             "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
             "itpd_tx_tipo AS plco_tx_Tipo, "
    
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_ORCADO, " & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_CRE, " & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_DEB, "
    
    XLT_SQL = XLT_SQL & _
      "(SELECT  isnull(SUM(VALOR),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADO_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_ORCADO_ANT, " & _
      "(SELECT  isnull(SUM(Credito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_CRE_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_CRE_ANT, " & _
      "(SELECT  isnull(SUM(Debito),0) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_REA_DEB_ANT' AND " & _
        " plco_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%')) AS VL_REA_DEB_ANT, " & _
      "(SELECT  SUM(Administracao) FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_ANT' " & _
        ") AS VL_ORCADM_ANT, "
        XLT_SQL = XLT_SQL & _
      "(SELECT  TOP 1 Administracao FROM TAB_TMP_ORCADO_REALIZADO " & _
        " WHERE CHAVE = '" & XLT_ChaveRelatorio & "' AND " & _
        " TIPO = 'VL_ORCADM_MES' " & _
        ") AS VL_ORCADM_MES "
        
    XLT_SQL = XLT_SQL & _
      "FROM  ItensPDiversos LEFT OUTER JOIN PlanosDiversos ON ItensPDiversos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo " & _
      "WHERE empr_cd_empresa = 1 AND PlanosDiversos.pldi_cd_codigo=" & CboPAlternativo.BoundText & _
      "ORDER BY itpd_cd_estruturado"
    
    'Monta os SQL de INSERT na tabela temporaria
    'Valor Orçado do Mês
    XLT_SQL_INSTABORCADO = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOORC & XLT_CONDICAOPCR & _
                            " GROUP BY itpd_cd_EstrutSM"
      
    XLT_SQL_INSTABORCADO_ADM_MES = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT TOP 1 '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_MES' AS TIPO, " & _
                            " NULL AS plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " orca_vl_administracao AS Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC & XLT_CONDICAOPCR

    'Valor Realizado (Crédito) do Mês
    XLT_SQL_INSTabRealizadoC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 Administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOCUS & XLT_CONDICAOPCRc & _
                            " GROUP BY itpd_cd_EstrutSM"
      
    'Valor Realizado (Débito) do Mês
    XLT_SQL_INSTabRealizadoD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 AS orca_vl_administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOCUS & XLT_CONDICAOPCRd & _
                            " GROUP BY itpd_cd_EstrutSM"

    'Valor Orçado Acumulado
    XLT_SQL_INSTabOrcadoAnt = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADO_ANT' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " isnull(SUM(VALOR),0) AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " isnull(SUM(orca_vl_administracao), 0) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY itpd_cd_EstrutSM"
    
    XLT_SQL_INSTABORCADO_ADM_ANT = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_ORCADM_ANT' AS TIPO, " & _
                            " CONVERT(VARCHAR, ConsORCOrcamentoPA.orca_nr_mes) plco_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " SUM(DISTINCT orca_vl_administracao) Administracao " & _
                            " FROM " & XLT_CONSULTA_ORC & _
                            " WHERE " & XLT_CONDICAOORC_ACUM & XLT_CONDICAOPCR & _
                            " GROUP BY CONVERT(VARCHAR, ConsORCOrcamentoPA.orca_nr_mes)"
    
    'Valor Realizado (Crédito) Acumulado
    XLT_SQL_INSTabRealizadoAntC = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_CRE_ANT' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " isnull(SUM(Credito),0) AS CREDITO, " & _
                            " 0 AS DEBITO, " & _
                            " 0 AS orca_vl_administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRc & _
                            " GROUP BY itpd_cd_EstrutSM"
    
    'Valor Realizado (Débito) Acumulado
    XLT_SQL_INSTabRealizadoAntD = " INSERT INTO TAB_TMP_ORCADO_REALIZADO " & _
                            " SELECT '" & XLT_ChaveRelatorio & "' AS CHAVE, " & _
                            " 'VL_REA_DEB_ANT' AS TIPO, " & _
                            " itpd_cd_EstrutSM, " & _
                            " 0 AS VALOR, " & _
                            " 0 AS CREDITO, " & _
                            " isnull(SUM(Debito),0) AS DEBITO, " & _
                            " 0 AS orca_vl_administracao " & _
                            " FROM " & XLT_CONSULTA_CUS & _
                            " WHERE pldi_cd_codigo=" & CboPAlternativo.BoundText & _
                            " AND " & XLT_CONDICAOCUS_ACUM & XLT_CONDICAOPCRd & _
                            " GROUP BY itpd_cd_EstrutSM"
  
  End If

  'Monta o SQL de DELETE da tabela temporária
  XLT_SQL_DELTabTemp = "DELETE FROM TAB_TMP_ORCADO_REALIZADO WHERE CHAVE = '" & XLT_ChaveRelatorio & "'"
  
  ' Popula a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO
  ConexaoRelatorio.Execute XLT_SQL_INSTabOrcadoAnt
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO_ADM_MES
  ConexaoRelatorio.Execute XLT_SQL_INSTABORCADO_ADM_ANT
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoD
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntC
  ConexaoRelatorio.Execute XLT_SQL_INSTabRealizadoAntD
  
  '****************************************************
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & PCodEmpresa)
  
  Dim XLD_VALORRATEADO As Double
  Dim XLD_VALORRATEADOACC As Double
 
  If chkIncluirRateio.Value = 1 Then
    XLD_VALORRATEADO = (-1) * funRelRateio(MskPCR.Text)
    XLD_VALORRATEADOACC = (-1) * funRelRateioAcumulado(MskPCR.Text)
  End If
  
  
  'Abre o relatório
  If (optValor.Value) Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOrcadoRealizadoVariacaoValor.rpt")
  Else
    If (OptSintetico.Value) Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOrcadoRealizado.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelOrcadoRealizadoAnalitico.rpt")
    End If
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o Relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(ChkResultado.Value)) + Chr(34)
    .GetItemByName("FAdministracao").Text = Chr(34) + Trim(Str(chkIncluirRateio.Value)) + Chr(34)
    
    If OptAlternativo.Value Then
      .GetItemByName("FTipo").Text = Chr(34) + "PA" + Chr(34)
      .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    Else
      .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
    End If
  End With
  If chkIncluirRateio.Value = 1 Then
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoMes").AddCurrentValue (XLD_VALORRATEADO)
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoAcumulado").AddCurrentValue (XLD_VALORRATEADOACC)
  Else
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoMes").AddCurrentValue (0#)
    XGR_RELATORIO.ParameterFields.GetItemByName("AdministracaoAcumulado").AddCurrentValue (0#)
  End If
  
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  ' Limpa a tabela temporária
  ConexaoRelatorio.Execute XLT_SQL_DELTabTemp

  Me.MousePointer = vbDefault
End Sub


