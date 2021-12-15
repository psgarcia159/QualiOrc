VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelOrcadoRealizadoTendencia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçado X Realizado X Tendência"
   ClientHeight    =   3165
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7845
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
   ScaleHeight     =   3165
   ScaleWidth      =   7845
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraPlanoAlternativo 
      Caption         =   "Plano Alternativo : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   800
      Left            =   1935
      TabIndex        =   8
      Top             =   307
      Width           =   5775
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelOrcadoRealizadoTendencia.frx":0000
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   315
         Width           =   5445
         _ExtentX        =   9604
         _ExtentY        =   556
         _Version        =   393216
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
      Height          =   800
      Left            =   135
      TabIndex        =   6
      Top             =   307
      Width           =   1575
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   120
         TabIndex        =   7
         Top             =   315
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   114688003
         CurrentDate     =   44197
      End
   End
   Begin VB.Frame FraCentroDeCusto 
      Caption         =   "Centro de Custo : "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   135
      TabIndex        =   2
      Top             =   1387
      Width           =   7575
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   120
         TabIndex        =   3
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelOrcadoRealizadoTendencia.frx":001E
         Height          =   315
         Left            =   1005
         TabIndex        =   4
         Top             =   315
         Width           =   5880
         _ExtentX        =   10372
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         BackColor       =   -2147483643
         ListField       =   "desccombo"
         BoundColumn     =   "cere_cd_estruturado"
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
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   330
         Left            =   7020
         TabIndex        =   5
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelOrcadoRealizadoTendencia.frx":0033
         Picture         =   "FrmRelOrcadoRealizadoTendencia.frx":0485
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6495
      TabIndex        =   1
      Top             =   2482
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5175
      TabIndex        =   0
      Top             =   2482
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2287
      Top             =   6480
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
      Left            =   127
      Top             =   6480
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
      Left            =   4807
      Top             =   6480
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
Attribute VB_Name = "FrmRelOrcadoRealizadoTendencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPcr_Click(Area As Integer)

  If CboPcr.Text <> "" Then
    
    MskPcr.Mask = ""
    MskPcr.Text = ""

    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    MskPcr.Text = CboPcr.BoundText
  
  End If
  
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdLimpar2_Click()
  CboPcr.Text = ""
  MskPcr.PromptInclude = False
  MskPcr = ""
  MskPcr.PromptInclude = True
  
End Sub

Private Sub dtpPeriodo_LostFocus()
    dtpPeriodo.Value = CDate("01/" + CStr(Month(dtpPeriodo.Value)) + "/" + CStr(Year(dtpPeriodo.Value)))
End Sub

Private Sub Form_Load()

    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
    dtpPeriodo.Value = "01/" & Format(Date, "YYYY")
    
End Sub

Private Sub MskPcr_GotFocus()
    MskPcr.Mask = ""
    If (Len(CboPcr.BoundText) <> 0) Then
        MskPcr.Text = CboPcr.BoundText + Space(Len(pPCRmascara) - Len(CboPcr.BoundText))
    End If
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If Trim(MskPcr.Text) <> "" Then
    MskPcr.Mask = Left(pPCRmascara, Len(Trim(MskPcr.Text)) + 1)
    MskPcr.PromptInclude = True
    CboPcr.BoundText = Trim(MskPcr.Text)
    If CboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If MskPcr.Visible = True Then MskPcr.SetFocus
    End If
    If Not IsNull(CboPcr.SelectedItem) Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    End If
  Else
    CboPcr.BoundText = 0
    CboPcr.Text = ""
  End If
  MskPcr.PromptInclude = True
End Sub

Private Sub CmdImprimir_Click()
  
    Dim FiltroEmpresa           As String
    Dim FiltroPeriodo           As String
    Dim FiltroCCusto            As String
    Dim FiltroPlanoAlternativo  As String
    Dim XLT_SQL                 As String
    Dim XLO_RSRELATORIO         As New ADODB.Recordset

    
    ' - Valida campos de seleção/parâmetros
    ' ---------------------------------------------------
    If CboPAlternativo.Text = "" Then
        MsgBox "Informe o plano alternativo", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    If CboPcr.Text = "" Then
        MsgBox "Informe o Centro de Custo", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    ' - Monta os filtros para impressão no Grid (Header)
    ' ---------------------------------------------------
    FiltroEmpresa = "Empresa: " & PEmpresa
    FiltroPeriodo = "Período: " & Format(dtpPeriodo.Value, "MM/YYYY")
    FiltroCCusto = "Centro Custo: " & DatPcr.Recordset.Fields("cere_cd_Estruturado") & " - " & DatPcr.Recordset.Fields("cere_tx_descricao").Value
    FiltroPlanoAlternativo = "Plano Alternativo: " & CboPAlternativo.Text
        
    ' - Monta o SQL para execução da Stored Procedure
    ' ---------------------------------------------------
    XLT_SQL = "EXEC sp_sel_orcadoXrealizadoXtendencia  " & _
              "@empr_cd_empresa   = " & PCodEmpresa & ", " & _
              "@pldi_cd_codigo    = " & CboPAlternativo.BoundText & ", " & _
              "@crestrutsm        = " & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & ", " & _
              "@mesAnoCompetencia = '" & Format(dtpPeriodo.Value, "YYYY-MM-DD") & "' "
  
    ' - Abre o recordset, executando o SQL
    ' ---------------------------------------------------
    Set XLO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
        
    ' - Passa filtros e recordset para FrmGrid2Excel
    ' ---------------------------------------------------
    FrmGrid2Excel.Caption = "Orçado X Realizado X Tendência"
    FrmGrid2Excel.lblFiltro01 = FiltroEmpresa
    FrmGrid2Excel.lblFiltro02 = FiltroCCusto
    FrmGrid2Excel.lblFiltro03 = FiltroPlanoAlternativo
    FrmGrid2Excel.lblFiltro04 = FiltroPeriodo
    FrmGrid2Excel.lblTitulo = "Planilha de Orçamento e Tendência"
    FrmGrid2Excel.TDBGrid1.Caption = "Orçado X Realizado X Tendência"
    FrmGrid2Excel.TDBGrid1.DataSource = XLO_RSRELATORIO
    FrmGrid2Excel.TDBGrid1.Refresh
    
    ' - Chama/instancia FrmGrid2Excel passando o recordset
    ' -----------------------------------------------------
    FrmGrid2Excel.StartGrid XLO_RSRELATORIO
        
    Me.MousePointer = vbDefault
    
End Sub


