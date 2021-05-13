VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmImportaExcel 
   Caption         =   "Importar Orçamento"
   ClientHeight    =   8910
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9750
   ControlBox      =   0   'False
   LinkTopic       =   "Importar Excel"
   ScaleHeight     =   8910
   ScaleWidth      =   9750
   StartUpPosition =   3  'Windows Default
   Begin ComctlLib.ProgressBar pbBarraProgresso 
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   7920
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   0
   End
   Begin VB.Frame Frame3 
      Caption         =   "Data Revisão"
      Height          =   1335
      Left            =   3960
      TabIndex        =   31
      Top             =   5880
      Width           =   1815
      Begin VB.TextBox txtLinhaDataRevisao 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   5
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox txtColunaDataRevisao 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   4
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label9 
         Caption         =   "Linha:"
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label8 
         Caption         =   "Coluna:"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Revisão"
      Height          =   1335
      Left            =   5880
      TabIndex        =   24
      Top             =   5880
      Width           =   1815
      Begin VB.TextBox txtColunaRevisao 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   6
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtLinhaRevisao 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   7
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Coluna:"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Linha:"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   840
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Mês Inicial"
      Height          =   1335
      Left            =   2040
      TabIndex        =   21
      Top             =   5880
      Width           =   1815
      Begin VB.TextBox txtLinhaMesInicial 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   3
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox txtColunaMesInicial 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Linha:"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label4 
         Caption         =   "Coluna:"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame 
      Caption         =   "Centro de Resultado"
      Height          =   1335
      Index           =   0
      Left            =   120
      TabIndex        =   18
      Top             =   5880
      Width           =   1815
      Begin VB.TextBox txtColunaCentroResultado 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   0
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtLinhaCentroResultado 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   1
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Coluna:"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Linha:"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   840
         Width           =   495
      End
   End
   Begin VB.Frame Valores 
      Caption         =   "Valores a partir de"
      Height          =   1335
      Left            =   7800
      TabIndex        =   15
      Top             =   5880
      Width           =   1815
      Begin VB.TextBox txtColunaValores 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   8
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtLinhaValores 
         Height          =   285
         Left            =   720
         MaxLength       =   1
         TabIndex        =   9
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Coluna:"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblColunaValores 
         Caption         =   "Linha:"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   840
         Width           =   495
      End
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   8640
      TabIndex        =   13
      Top             =   8400
      Width           =   900
   End
   Begin VB.CommandButton CmdProcurar 
      Caption         =   "Procurar..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   8520
      TabIndex        =   10
      Top             =   7440
      Width           =   1095
   End
   Begin VB.TextBox txtArquivo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   14
      Top             =   7440
      Width           =   7335
   End
   Begin VB.CommandButton CmdImportarPlanilha 
      Caption         =   "&Importar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7440
      TabIndex        =   12
      Top             =   8400
      Width           =   900
   End
   Begin MSComDlg.CommonDialog dlgArquivo 
      Left            =   120
      Top             =   8280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   2160
      TabIndex        =   35
      Top             =   5160
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "FrmImportaExcel.frx":0000
      Height          =   330
      Left            =   3045
      TabIndex        =   36
      Top             =   5160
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
   Begin Threed.SSCommand CmdLimpar 
      Height          =   330
      Left            =   9060
      TabIndex        =   37
      Top             =   5160
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmImportaExcel.frx":0015
      Picture         =   "FrmImportaExcel.frx":0467
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   7680
      Top             =   4680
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
   Begin VB.Label Label 
      Caption         =   "Centro de Resultado:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   34
      Top             =   5240
      Width           =   1935
   End
   Begin VB.Label Label 
      Caption         =   "Exemplo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   29
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label Label 
      Caption         =   $"FrmImportaExcel.frx":0579
      Height          =   855
      Index           =   0
      Left            =   1440
      TabIndex        =   28
      Top             =   120
      Width           =   7935
   End
   Begin VB.Label lblInstrucoes 
      Caption         =   "Instruções:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   27
      Top             =   120
      Width           =   975
   End
   Begin VB.Image Image 
      BorderStyle     =   1  'Fixed Single
      Height          =   3960
      Left            =   1440
      Picture         =   "FrmImportaExcel.frx":06FA
      Top             =   1080
      Width           =   6030
   End
   Begin VB.Label lblArquivo 
      Caption         =   "Arquivo:"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   7440
      Width           =   735
   End
End
Attribute VB_Name = "FrmImportaExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdImportarPlanilha_Click()
    On Error GoTo TrataErro

    Dim xl As New Excel.Application
    Dim xlw As Excel.Workbook
    Dim XLO_RS As ADODB.Recordset
        
    Dim XLI_ANO As Integer
    Dim XLI_MES As Integer
    Dim XLI_REVISAO As Integer
    Dim XLI_CENTRORESULTADO As Integer
    Dim XLI_CONTACONTABIL As Integer
    Dim XLD_VALOR As Double
    Dim XLD_DATAREVISAO As Date
    
    Dim XLI_TAMANHOBARRA As Integer
    Dim XLI_LINHAS As Integer
    Dim XLI_COLUNAS As Integer
    
    Dim XLB_CONTROLE As Boolean
    Dim XLI_I As Integer
    Dim XLI_J As Integer
    
    XGT_SQL = ""
  
    If FunObrigatorioTXT(txtColunaCentroResultado, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtLinhaCentroResultado, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtColunaMesInicial, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtLinhaMesInicial, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtColunaDataRevisao, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtLinhaDataRevisao, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtColunaRevisao, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtLinhaRevisao, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtColunaValores, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtLinhaValores, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioTXT(txtArquivo, "Campo obrigatório") Then Exit Sub
    If FunObrigatorioCBO(CboPcr, "Campo obrigatório") Then Exit Sub
    
    If IsNumeric(txtColunaCentroResultado) Then
        MsgBox "Coluna do Centro de Resultado não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If Not IsNumeric(txtLinhaCentroResultado) Then
        MsgBox "Linha do Centro de Resultado não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If IsNumeric(txtColunaMesInicial) Then
        MsgBox "Coluna do Mês Inicial não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If Not IsNumeric(txtLinhaMesInicial) Then
        MsgBox "Linha do Mês Inicial não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If IsNumeric(txtColunaDataRevisao) Then
        MsgBox "Coluna da Data de Revisão não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If Not IsNumeric(txtLinhaDataRevisao) Then
        MsgBox "Linha da Data de Revisão não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If IsNumeric(txtColunaRevisao) Then
        MsgBox "Coluna da Revisão não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If Not IsNumeric(txtLinhaRevisao) Then
        MsgBox "Linha da Revisão não é número", vbExclamation, "Aviso"
        Exit Sub
    End If
    If IsNumeric(txtColunaValores) Then
        MsgBox "Coluna dos valores", vbExclamation, "Aviso"
        Exit Sub
    End If
    If Not IsNumeric(txtLinhaValores) Then
        MsgBox "Linha dos valores", vbExclamation, "Aviso"
        Exit Sub
    End If
      
    txtColunaCentroResultado.Enabled = False
    txtLinhaCentroResultado.Enabled = False
    txtColunaMesInicial.Enabled = False
    txtLinhaMesInicial.Enabled = False
    txtColunaDataRevisao.Enabled = False
    txtLinhaDataRevisao.Enabled = False
    txtColunaRevisao.Enabled = False
    txtLinhaRevisao.Enabled = False
    txtColunaValores.Enabled = False
    txtLinhaValores.Enabled = False
    txtArquivo.Enabled = False
    CmdProcurar.Enabled = False
    CmdImportarPlanilha.Enabled = False

   
    Set xlw = xl.Workbooks.Open(txtArquivo.Text)
    
    XLB_CONTROLE = False
    For XLI_I = 0 To xlw.Sheets.Count - 1 Step 1
        If xlw.Sheets(XLI_I + 1).Name = "ORCAMENTO" Then
            XLB_CONTROLE = True
        End If
    Next XLI_I
    
    If (Not XLB_CONTROLE) Then
        MsgBox "A pasta de trabalho não contém uma planilha nomeada como ""ORCAMENTO"".", vbExclamation, "Aviso"
        xlw.Close False
        Set xlw = Nothing
        Set xl = Nothing
        Exit Sub
    End If
    xlw.Sheets("ORCAMENTO").Select


    Dim XLT_CR As String
    XLT_CR = CStr(xlw.Application.Cells(CInt(txtLinhaCentroResultado.Text), CInt(Asc(txtColunaCentroResultado.Text) - 64)).Value)
    
    If (XLT_CR <> DatPcr.Recordset.Fields("cere_cd_estruturado")) Then
        MsgBox "O centro de resultado escolhido é diferente do presente no arquivo", vbExclamation, "Aviso"
        txtColunaCentroResultado.Enabled = True
        txtLinhaCentroResultado.Enabled = True
        txtColunaMesInicial.Enabled = True
        txtLinhaMesInicial.Enabled = True
        txtColunaDataRevisao.Enabled = True
        txtLinhaDataRevisao.Enabled = True
        txtColunaRevisao.Enabled = True
        txtLinhaRevisao.Enabled = True
        txtColunaValores.Enabled = True
        txtLinhaValores.Enabled = True
        txtArquivo.Enabled = True
        CmdProcurar.Enabled = True
        CmdImportarPlanilha.Enabled = True
        
        If Not xl Is Nothing Then
            xlw.Close False
            Set xlw = Nothing
            Set xl = Nothing
        End If
     
        Exit Sub
    End If
    

    'PEGANDO O ID DO CR PORQUE NAO VEM NO ARQUIVO EXCEL
    XGT_SQL = XGT_SQL & "SELECT "
    XGT_SQL = XGT_SQL & "   cere_cd_pcr "
    XGT_SQL = XGT_SQL & "FROM "
    XGT_SQL = XGT_SQL & "CentroResultados "
    XGT_SQL = XGT_SQL & "WHERE cere_cd_Estruturado = '" & CStr(xlw.Application.Cells(CInt(txtLinhaCentroResultado.Text), CInt(Asc(txtColunaCentroResultado.Text) - 64)).Value) & "' "
    XGT_SQL = XGT_SQL & "AND empr_cd_empresa = " & CStr(PCodEmpresa)
    
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    While Not XLO_RS.EOF
        XLI_CENTRORESULTADO = XLO_RS!cere_cd_Pcr
        XLO_RS.MoveNext
    Wend
    XLO_RS.Close
    XGT_SQL = ""

    'ANO E MES INICIAL DO ORCAMENTO.
    'O INCREMENTO DOS MESES SERÁ FEITO NAS COLUNAS DO EXCEL
    XLI_ANO = Year(CDate(xlw.Application.Cells(CInt(txtLinhaDataRevisao.Text), CInt(Asc(txtColunaDataRevisao.Text) - 64)).Value))
    XLI_MES = Month(CDate(xlw.Application.Cells(CInt(txtLinhaDataRevisao.Text), CInt(Asc(txtColunaDataRevisao.Text) - 64)).Value))
    
    'REVISAO DE REFERENCIA
    XLI_REVISAO = CInt(xlw.Application.Cells(CInt(txtLinhaRevisao.Text), CInt(Asc(txtColunaRevisao.Text) - 64)).Value)
    
    'DATA REVISAO
    XLD_DATAREVISAO = CDate(xlw.Application.Cells(CInt(txtLinhaDataRevisao.Text), CInt(Asc(txtColunaDataRevisao.Text) - 64)).Value)
    
    'ESSA CONSULTRA TRARÁ AS CONTAS CONTABEIS QUE PARTICIPAM DO ORCAMENTO (plco_tx_orcamento = 'S')
    'ESSE RECORDSET FICARÁ ABERTO E USAREI ELE PARA CONSULTAR O ID DA CONTA CONTABIL
    'UMA VEZ QUE ESSA INFORMACAO NAO VEM NA PLANILHA EXCEL. NO EXCEL VEM O CODIGO REDUZIO E
    'CODIGO ESTRUTURADO. BASTA COMPARAR.
    'A INFORMACAO DA NATUREZA EH UTIL PARA LANCAR VALOR POSITIVO OU NEGATIVO NO ORCAMENTO
    'SENDO DESPESA, NEGATIVO. RECEITA, POSITIVO
    XGT_SQL = XGT_SQL & "SELECT "
    XGT_SQL = XGT_SQL & "   plco_cd_Conta Conta, "
    XGT_SQL = XGT_SQL & "   plco_cd_CodReduzido CodigoReduzido, "
    XGT_SQL = XGT_SQL & "   plco_cd_Estruturado Estruturado, "
    XGT_SQL = XGT_SQL & "   plco_tx_DescContabil Descricao, "
    XGT_SQL = XGT_SQL & "   CASE "
    XGT_SQL = XGT_SQL & "       WHEN natu_cd_natureza = 1 then 'ATIVO' "
    XGT_SQL = XGT_SQL & "       WHEN natu_cd_natureza = 2 then 'PASSIVO' "
    XGT_SQL = XGT_SQL & "       WHEN natu_cd_natureza = 3 then 'RECEITA' "
    XGT_SQL = XGT_SQL & "       WHEN natu_cd_natureza = 4 then 'DESPESA' "
    XGT_SQL = XGT_SQL & "   END AS Natureza "
    XGT_SQL = XGT_SQL & "FROM PlanoContas "
    XGT_SQL = XGT_SQL & "WHERE "
    XGT_SQL = XGT_SQL & "plco_tx_orcamento = 'S' AND empr_cd_Empresa  = " & CStr(PCodEmpresa) & " order by plco_cd_estruturado"
    
    SubQOpenRecordset XLO_RS, XGT_SQL, Estatico
    
    XLI_I = CInt(txtLinhaValores.Text)
    XLI_J = CInt(Asc(txtColunaValores.Text) - 64)
    
    While xlw.Application.Cells(CInt(txtLinhaValores.Text) - 1, XLI_J).Value <> ""
        XLI_J = XLI_J + 1
    Wend
    
    While xlw.Application.Cells(XLI_I, 3).Value <> ""
        XLI_I = XLI_I + 1
    Wend
    
    XLI_LINHAS = (XLI_I - CInt(txtLinhaValores.Text))
    XLI_COLUNAS = (XLI_J - CInt(Asc(txtColunaValores.Text) - 64))
    pbBarraProgresso.Max = (XLI_I - CInt(txtLinhaValores.Text)) * (XLI_J - CInt(Asc(txtColunaValores.Text) - 64))
    
    XLI_I = CInt(txtLinhaValores.Text)
    XLI_J = CInt(Asc(txtColunaValores.Text) - 64)
    While XLI_J < CInt(Asc(txtColunaValores.Text) - 64) + XLI_COLUNAS
        XLI_I = CInt(txtLinhaValores.Text)
        XLI_ANO = Year(CDate(xlw.Application.Cells(CInt(txtLinhaValores.Text) - 1, XLI_J).Value))
        XLI_MES = Month(CDate(xlw.Application.Cells(CInt(txtLinhaValores.Text) - 1, XLI_J).Value))
                
        If CDate(xlw.Application.Cells(CInt(txtLinhaValores.Text) - 1, XLI_J).Value) >= _
        CDate(xlw.Application.Cells(CInt(txtLinhaDataRevisao.Text), CInt(Asc(txtColunaDataRevisao.Text) - 64)).Value) Then
         
            While xlw.Application.Cells(XLI_I, 3).Value <> ""
                If (xlw.Application.Cells(XLI_I, 2).Value <> "") Then
                    
                    
                    If (XLI_I < CInt(XLO_RS.RecordCount / 2)) Then
                        XLO_RS.MoveFirst
                        XLB_CONTROLE = True
                        While Not XLO_RS.EOF And XLB_CONTROLE
                            If XLO_RS!CodigoReduzido = Trim(xlw.Application.Cells(XLI_I, 2).Value) And _
                                XLO_RS!Estruturado = xlw.Application.Cells(XLI_I, 1).Value Then
                                XLB_CONTROLE = False
                            Else
                                XLO_RS.MoveNext
                            End If
                        Wend
                    Else
                        XLO_RS.MoveLast
                        XLB_CONTROLE = True
                        While Not XLO_RS.BOF And XLB_CONTROLE
                            
                            If XLO_RS!CodigoReduzido = Trim(xlw.Application.Cells(XLI_I, 2).Value) And _
                                XLO_RS!Estruturado = xlw.Application.Cells(XLI_I, 1).Value Then
                                XLB_CONTROLE = False
                            Else
                                XLO_RS.MovePrevious
                            End If
                            
                        Wend
                    End If
                    
                    If (Not XLO_RS.EOF And Not XLO_RS.BOF) Then
                        Conexao.Execute _
                            "INSERT INTO Orcamento(" & _
                            "  orca_nr_Ano," & _
                            "  orca_nr_Mes," & _
                            "  orca_nr_Revisao," & _
                            "  cere_cd_PCR," & _
                            "  plco_cd_conta," & _
                            "  orca_vl_valor," & _
                            "  orca_dt_revisao," & _
                            "  orca_tx_UltRevisao, " & _
                            "  orca_vl_administracao) " & _
                            " VALUES(" & _
                              XLI_ANO & "," & _
                              XLI_MES & "," & _
                              XLI_REVISAO & "," & _
                              "'" & XLI_CENTRORESULTADO & "'," & _
                              "'" & XLO_RS!Conta & "'," & _
                              FunTrataFloat(IIf(XLO_RS!Natureza = "RECEITA", CDbl(xlw.Application.Cells(XLI_I, XLI_J).Value), (-1) * CDbl(xlw.Application.Cells(XLI_I, XLI_J).Value))) & "," & _
                              FunNuloData(XLD_DATAREVISAO, NomeSgbd) & "," & _
                              "'S', " & _
                              FunTrataFloat((-1) * Abs(CDbl(xlw.Application.Cells(120, XLI_J).Value))) & ")"
                              
                        Conexao.Execute "UPDATE ORCAMENTO SET orca_tx_UltRevisao = 'N' WHERE cere_cd_PCR = " & XLI_CENTRORESULTADO & " AND orca_nr_Revisao <> " & XLI_REVISAO & " AND orca_nr_Ano = " & XLI_ANO & " AND orca_nr_Mes = " & XLI_MES & " AND plco_cd_conta = '" & XLO_RS!Conta & "'"
                    End If
                    
                End If
                
                If (pbBarraProgresso.Value + 1 < pbBarraProgresso.Max) Then pbBarraProgresso.Value = pbBarraProgresso.Value + 1
                DoEvents
                XLI_I = XLI_I + 1
            Wend
        Else
            pbBarraProgresso.Value = pbBarraProgresso.Value + XLI_LINHAS - 1
        End If
        
        XLI_J = XLI_J + 1
        If (pbBarraProgresso.Value + 1 < pbBarraProgresso.Max) Then pbBarraProgresso.Value = pbBarraProgresso.Value + 1
        DoEvents
    Wend
    

    ' Fechar a planilha sem salvar alterações
    ' Para salvar mude False para True

    xlw.Close False

    ' Liberamos a memória

    Set xlw = Nothing
    Set xl = Nothing
    
    XLO_RS.Close
    Set XLO_RS = Nothing
    

    MsgBox "Operação efetuada com sucesso", vbInformation, "Informação"
    
Exit Sub

TrataErro:

    If Not xl Is Nothing Then
        xlw.Close False
        Set xlw = Nothing
        Set xl = Nothing
    End If
    
    If Not xl Is Nothing Then
        Set xl = Nothing
    End If
    
    If Not XLO_RS Is Nothing Then
        XLO_RS.Close
        Set XLO_RS = Nothing
    End If
    
    txtColunaCentroResultado.Enabled = True
    txtLinhaCentroResultado.Enabled = True
    txtColunaMesInicial.Enabled = True
    txtLinhaMesInicial.Enabled = True
    txtColunaDataRevisao.Enabled = True
    txtLinhaDataRevisao.Enabled = True
    txtColunaRevisao.Enabled = False
    txtLinhaRevisao.Enabled = False
    txtColunaValores.Enabled = True
    txtLinhaValores.Enabled = True
    txtArquivo.Enabled = True
    CmdProcurar.Enabled = True
    CmdImportarPlanilha.Enabled = True


    funTrataErros (ComMensagem)

End Sub

Private Sub CmdLimpar_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr = ""
    MskPcr.PromptInclude = True
End Sub

Private Sub CmdProcurar_Click()
On Error GoTo TrataErro

    Dim xl As New Excel.Application
    Dim xlw As Excel.Workbook
    
    
    dlgArquivo.CancelError = False
    dlgArquivo.InitDir = "c:\"
    dlgArquivo.Filter = "Microsoft Office Excel (*.xls)|*.xls"
    dlgArquivo.ShowOpen
    
    If dlgArquivo.FileName = "" Then
        Exit Sub
    End If
    
    If dlgArquivo.FileName <> "" Then
        txtArquivo.Text = dlgArquivo.FileName
    End If

Exit Sub
TrataErro:

    funTrataErros (ComMensagem)

End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub CboPcr_LostFocus()
  MskPcr_LostFocus
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MskPcr_LostFocus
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
    End If
 End If
  MskPcr.PromptInclude = True
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    MskPcr.PromptInclude = False
    MskPcr.Text = CboPcr.BoundText
    MskPcr.PromptInclude = True
  End If
End Sub

Private Sub Form_Load()
    
    If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamento", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If

    If Left(PEmpresa, 10) = "QUALIDADOS" Then
        
        txtColunaCentroResultado.Text = "D"
        txtColunaMesInicial.Text = "D"
        txtColunaDataRevisao.Text = "D"
        txtColunaRevisao.Text = "D"
        txtColunaValores.Text = "F"
        
        txtLinhaCentroResultado.Text = "3"
        txtLinhaMesInicial.Text = "4"
        txtLinhaDataRevisao.Text = "5"
        txtLinhaRevisao.Text = "6"
        txtLinhaValores.Text = "9"
        
    End If
End Sub
