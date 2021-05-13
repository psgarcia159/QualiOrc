VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRelRealizadoPlanoAlternativo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçado x Realizado (Plano Alternativo)"
   ClientHeight    =   3570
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
   ScaleHeight     =   3570
   ScaleWidth      =   7845
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Plano Alternativo"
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
      Left            =   120
      TabIndex        =   11
      Top             =   990
      Width           =   7575
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelRealizadoPlanoAlternativo.frx":0000
         Height          =   315
         Left            =   120
         TabIndex        =   12
         Top             =   315
         Width           =   7250
         _ExtentX        =   12779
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
      Height          =   800
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   7575
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1800
         TabIndex        =   7
         Top             =   315
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   65339395
         CurrentDate     =   37610
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4800
         TabIndex        =   8
         Top             =   315
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   65339395
         CurrentDate     =   37610
      End
      Begin VB.Label Label2 
         Caption         =   "Início:"
         Height          =   255
         Left            =   1200
         TabIndex        =   10
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "Fim:"
         Height          =   255
         Left            =   4440
         TabIndex        =   9
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Centro de Custo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   880
      Left            =   120
      TabIndex        =   2
      Top             =   1905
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
         Bindings        =   "FrmRelRealizadoPlanoAlternativo.frx":001E
         Height          =   330
         Left            =   1005
         TabIndex        =   4
         Top             =   315
         Width           =   5880
         _ExtentX        =   10372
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
         Left            =   7020
         TabIndex        =   5
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelRealizadoPlanoAlternativo.frx":0033
         Picture         =   "FrmRelRealizadoPlanoAlternativo.frx":0485
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6480
      TabIndex        =   1
      Top             =   3000
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   5160
      TabIndex        =   0
      Top             =   3000
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2280
      Top             =   4440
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
      Top             =   4440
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
      Top             =   4440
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
Attribute VB_Name = "FrmRelRealizadoPlanoAlternativo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPcr_Click(Area As Integer)

  If CboPcr.Text <> "" Then
    
    MskPcr.Mask = ""
    MskPcr.Text = ""

    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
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

Private Sub dtpInicio_LostFocus()
    dtpInicio.Value = CDate("01/" + CStr(Month(dtpInicio.Value)) + "/" + CStr(Year(dtpInicio.Value)))
End Sub

Private Sub dtpFim_LostFocus()
    dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" + CStr(Month(dtpFim.Value)) + "/" + CStr(Year(dtpFim.Value)))))
End Sub


Private Sub Form_Load()

    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
    dtpInicio.Value = "01/" & Format(Date, "YYYY")
    dtpFim.Value = "12/" & Format(Date, "YYYY")
    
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
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    End If
  Else
    CboPcr.BoundText = 0
    CboPcr.Text = ""
  End If
  MskPcr.PromptInclude = True
End Sub



Private Sub CmdImprimir_Click()
  
    Dim FiltroPeriodo As String
    Dim FiltroCCusto  As String
    Dim FiltroPlanoAlternativo As String
    Dim XLT_SQL As String
    
  
    If CboPAlternativo.Text = "" Then
        MsgBox "Informe o plano alternativo", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    FiltroPlanoAlternativo = CboPAlternativo.Text
    FiltroPeriodo = "Período: " & Format(dtpInicio.Value, "MM/YYYY") & " a " & Format(dtpFim.Value, "MM/YYYY")
    
    If CboPcr.Text <> "" Then
        FiltroCCusto = "Centro Custo: " & DatPcr.Recordset.Fields("cere_tx_descricao").Value
    Else
        FiltroCCusto = "Centro Custo: Geral"
    End If

    XLT_SQL = "EXEC sp_CONSRelRealizadoPlanoAlternativo  " & _
      "@idEmpresa = " & PCodEmpresa & ", " & _
      "@idPlanoDiversos = " & CboPAlternativo.BoundText & ", " & _
      "@idCentroCusto = " & IIf(CboPcr.Text <> "", DatPcr.Recordset.Fields("cere_cd_pcr").Value, "Null") & ", " & _
      "@dataInicial = '" & Format(dtpInicio.Value, "MM/DD/YYYY") & "', " & _
      "@dataFinal = '" & Format(dtpFim.Value, "MM/DD/YYYY") & "' "
  
    '****************************************************
    'Abre o recordset
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & PCodEmpresa)
    
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRealizadoPlanoAlternativo.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
    'Ativa o Relatório
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPlanoAlternativo").Text = Chr(34) + FiltroPlanoAlternativo + Chr(34)
        .GetItemByName("FiltroCR").Text = Chr(34) + FiltroCCusto + Chr(34)
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
    End With
  
    FrmVisRelatorios.Caption = "Orçado X Realizado (Plano Alternativo)"
    With FrmVisRelatorios
      .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
      .SubVerRelatorio XGR_RELATORIO, ""
    End With
    
    
    Me.MousePointer = vbDefault
End Sub


