VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmInclusaoSaldoPAlternativo 
   Caption         =   "Cadastro de Saldo de Plano Alternativo"
   ClientHeight    =   3645
   ClientLeft      =   60
   ClientTop       =   375
   ClientWidth     =   8520
   LinkTopic       =   "Form1"
   ScaleHeight     =   3645
   ScaleWidth      =   8520
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdIncluir 
      Caption         =   "&Incluir"
      Height          =   375
      Left            =   5280
      TabIndex        =   8
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6600
      TabIndex        =   7
      Top             =   3120
      Width           =   1215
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
      Left            =   240
      TabIndex        =   3
      Top             =   2025
      Width           =   7575
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   120
         TabIndex        =   4
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmInclusaoSaldoPAlternativo.frx":0000
         Height          =   330
         Left            =   1005
         TabIndex        =   5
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
         TabIndex        =   6
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmInclusaoSaldoPAlternativo.frx":0015
         Picture         =   "FrmInclusaoSaldoPAlternativo.frx":0467
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ano:"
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
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   7575
      Begin VB.TextBox TxtAno 
         Height          =   330
         Left            =   120
         MaxLength       =   4
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
   End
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
      Left            =   240
      TabIndex        =   0
      Top             =   1110
      Width           =   7575
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmInclusaoSaldoPAlternativo.frx":0579
         Height          =   315
         Left            =   120
         TabIndex        =   1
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2400
      Top             =   4560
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
      Left            =   240
      Top             =   4560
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
      Left            =   4920
      Top             =   4560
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
Attribute VB_Name = "FrmInclusaoSaldoPAlternativo"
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

'
' Subrotinas comentadas por não serem utilizadas no formulário atual
'
'Private Sub dtpInicio_LostFocus()
'    dtpInicio.Value = CDate("01/" + CStr(Month(dtpInicio.Value)) + "/" + CStr(Year(dtpInicio.Value)))
'End Sub
'
'Private Sub dtpFim_LostFocus()
'    dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, CDate("01/" + CStr(Month(dtpFim.Value)) + "/" + CStr(Year(dtpFim.Value)))))
'End Sub


Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    ' tratamento do conteudo do ano
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 45 Then
        KeyAscii = 13
    End If
End Sub

Private Sub Form_Load()

    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
   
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



Private Sub CmdIncluir_Click()
  
    Dim ano As Integer
    Dim centroCusto  As String
    Dim planoAlternativo As Integer
    Dim XLT_SQL As String
    
    
    If TxtAno.Text = "" Then
        MsgBox "Informe o ano", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    ano = Val(TxtAno.Text)
    If ano < 1900 Or ano > 3000 Then
        MsgBox "Informe o ano correto", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    If CboPAlternativo.Text = "" Then
        MsgBox "Informe o plano alternativo", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    If CboPcr.Text = "" Then
        MsgBox "Informe o centro de custo", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
   
    planoAlternativo = CboPAlternativo.BoundText
    centroCusto = CboPcr.BoundText
    Dim sqlString As String
    Dim CentroCustoId As String
    Dim Tb_CentroResultados As ADODB.Recordset
    sqlString = "SELECT * FROM CentroResultados WHERE cere_cd_Estruturado = '" & centroCusto & "' and  empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset Tb_CentroResultados, sqlString, Estatico
    While Not Tb_CentroResultados.EOF
        CentroCustoId = Tb_CentroResultados("cere_cd_Pcr").Value
        Tb_CentroResultados.MoveNext
    Wend
    
    Dim Tb_Saldo As ADODB.Recordset
    
    sqlString = "SELECT * FROM PlanosDiversosSaldo WHERE cere_cd_Pcr = '" & CentroCustoId & "' and  pldi_cd_codigo = '" & planoAlternativo & "' and plds_nr_ano = " & ano
    
    SubQOpenRecordset Tb_Saldo, sqlString, Estatico


    If Tb_Saldo.EOF Then
        Conexao.BeginTrans
        FrmInclusaoSaldoPAlternativo.MousePointer = vbHourglass
        XGT_SQL = "INSERT INTO PlanosDiversosSaldo (cere_cd_Pcr, pldi_cd_codigo, plds_nr_ano)" & _
              "VALUES ('" & CentroCustoId & "','" & planoAlternativo & "','" & ano & "')"
        Conexao.Execute XGT_SQL
        Conexao.CommitTrans
        FrmInclusaoSaldoPAlternativo.MousePointer = vbDefault
        XGB_RESPOSTA = True
        Unload Me
    Else
        MsgBox "Registro já existe", vbInformation, "Aviso"
    End If
    FrmInclusaoSaldoPAlternativo.MousePointer = vbDefault
    
End Sub


