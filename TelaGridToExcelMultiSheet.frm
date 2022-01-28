VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaGridToExcelMultiSheet 
   ClientHeight    =   9255
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   19905
   LinkTopic       =   "Form1"
   ScaleHeight     =   9255
   ScaleWidth      =   19905
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   360
      Left            =   10005
      TabIndex        =   9
      Top             =   8520
      Width           =   1815
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "Exportar para Excel"
      Height          =   360
      Left            =   8085
      TabIndex        =   8
      Top             =   8520
      Width           =   1815
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   5535
      Left            =   240
      TabIndex        =   7
      Top             =   2640
      Width           =   19605
      _ExtentX        =   34581
      _ExtentY        =   9763
      _LayoutType     =   0
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   2
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   953
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   15790320
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=2"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   15790320
      RowDividerColor =   15790320
      RowSubDividerColor=   15790320
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=Tahoma"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Named:id=33:Normal"
      _StyleDefs(45)  =   ":id=33,.parent=0"
      _StyleDefs(46)  =   "Named:id=34:Heading"
      _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(48)  =   ":id=34,.wraptext=-1"
      _StyleDefs(49)  =   "Named:id=35:Footing"
      _StyleDefs(50)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(51)  =   "Named:id=36:Selected"
      _StyleDefs(52)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(53)  =   "Named:id=37:Caption"
      _StyleDefs(54)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(55)  =   "Named:id=38:HighlightRow"
      _StyleDefs(56)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(57)  =   "Named:id=39:EvenRow"
      _StyleDefs(58)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(59)  =   "Named:id=40:OddRow"
      _StyleDefs(60)  =   ":id=40,.parent=33"
      _StyleDefs(61)  =   "Named:id=41:RecordSelector"
      _StyleDefs(62)  =   ":id=41,.parent=34"
      _StyleDefs(63)  =   "Named:id=42:FilterBar"
      _StyleDefs(64)  =   ":id=42,.parent=33"
   End
   Begin VB.PictureBox PictureLogo 
      BorderStyle     =   0  'None
      Height          =   2175
      Left            =   240
      Picture         =   "TelaGridToExcelMultiSheet.frx":0000
      ScaleHeight     =   2175
      ScaleWidth      =   2175
      TabIndex        =   0
      Top             =   120
      Width           =   2175
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   240
      Top             =   8400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblFiltro02 
      Caption         =   "Filtro #2"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   1920
      Width           =   7575
   End
   Begin VB.Label lblFiltro01 
      Caption         =   "Filtro #1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   5
      Top             =   1440
      Width           =   7575
   End
   Begin VB.Label lblTitulo 
      Caption         =   "Titulo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2640
      TabIndex        =   4
      Top             =   840
      Width           =   13695
   End
   Begin VB.Label lblFiltro03 
      Caption         =   "Filtro #3"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10440
      TabIndex        =   3
      Top             =   1440
      Width           =   7575
   End
   Begin VB.Label lblQualidados 
      Caption         =   "QUALIDADOS C. E SISTEMAS LTDA SALVADOR"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2640
      TabIndex        =   2
      Top             =   120
      Width           =   13695
   End
   Begin VB.Label lblFiltro04 
      Caption         =   "Filtro #4"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10440
      TabIndex        =   1
      Top             =   1920
      Width           =   7575
   End
End
Attribute VB_Name = "TelaGridToExcelMultiSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
' - Declaração/Dimensionamento de objetos utilizados na interface com Excel
' -------------------------------------------------------------------------
Dim XLT_SQL()           As String
Dim XLT_FILTRO_01()     As String
Dim XLT_FILTRO_02()     As String
Dim XLT_FILTRO_03()     As String
Dim XLT_FILTRO_04()     As String
Dim XLT_SHEET_TITLE()   As String
Dim XLT_SHEET_LABEL()   As String

Dim XLO_RECORDSET       As ADODB.Recordset
Dim XLO_FIELD           As ADODB.Field
Dim XLO_FIELD_VALUE     As Variant
Dim XLO_XLAPP           As Object
Dim XLO_XLBOOK          As Object
Dim XLO_XLSHEET         As Object


Option Explicit

'
' - Subrotina para criar/montar a tela do Grid
'   Recebe e armazena os arrays de objetos, passados como parâmetros para a
'   rotina, monta o Grid e executa o método Show (habilita a montagem e
'   visualização da tela)
' -----------------------------------------------------------------------------
Public Sub BuildGrid(SCRIPT() As String, FILTRO_01() As String, FILTRO_02() As String, FILTRO_03() As String, FILTRO_04() As String, SHEET_TITLE() As String, SHEET_LABEL() As String)

    Dim XLI_I           As Integer
    
    '
    ' - Armazena todos parâmetros passados na chamada da Subrotina em variáveis
    '   locais, para uso na exportação (CmdExportar) das planilhas para o Excel
    ' -------------------------------------------------------------------------
    XLT_SQL = SCRIPT
    XLT_FILTRO_01 = FILTRO_01
    XLT_FILTRO_02 = FILTRO_02
    XLT_FILTRO_03 = FILTRO_03
    XLT_FILTRO_04 = FILTRO_04
    XLT_SHEET_TITLE = SHEET_TITLE
    XLT_SHEET_LABEL = SHEET_LABEL
                
    XLI_I = LBound(XLT_SQL)

    '
    ' - Abre o Recordset (ADODB.Recordset) com a 1a. ocorrência do array de
    '   SQLs passado como parâmetro (a planilha consolidada por definição)
    ' -------------------------------------------------------------------------
    Set XLO_RECORDSET = ConexaoRelatorio.Execute(XLT_SQL(XLI_I))
    
    '
    ' - Verifica se Recordset tem conteúdo
    ' -------------------------------------------------------------------------
    If XLO_RECORDSET.State <> 1 Then

        MsgBox "Não foram encontrados registros para mostrar", vbInformation, "INFORMAÇÃO"

        Unload Me
        
        Exit Sub

    ElseIf XLO_RECORDSET.BOF Or XLO_RECORDSET.EOF Then

        MsgBox "Não foram encontrados registros para mostrar", vbInformation, "INFORMAÇÃO"

        Unload Me
        
        Exit Sub

    End If

    '
    ' - Monta a Tela e o Grid, com o 1o. elemento dos arrays
    ' -------------------------------------------------------------------------
    Me.Caption = XLT_SHEET_TITLE(XLI_I)
    Me.lblTitulo = XLT_SHEET_TITLE(XLI_I)
    Me.lblFiltro01 = XLT_FILTRO_01(XLI_I)
    Me.lblFiltro02 = XLT_FILTRO_02(XLI_I)
    Me.lblFiltro03 = XLT_FILTRO_03(XLI_I)
    Me.lblFiltro04 = XLT_FILTRO_04(XLI_I)
    Me.TDBGrid1.Caption = XLT_SHEET_TITLE(XLI_I)
    Me.TDBGrid1.DataSource = XLO_RECORDSET
    Me.TDBGrid1.Refresh
    
    '
    ' - Exibe o GRID
    ' -------------------------------------------------------------------------
    Me.Show

End Sub

Private Sub CmdCancelar_Click()

  Unload Me
  
End Sub

Private Sub CmdExportar_Click()
    
    '
    ' - Dimensiona/declara os objetos a serem criados/utilizados
    ' -------------------------------------------------------------------------
    Dim XLI_I           As Integer
    Dim XLI_J           As Integer
    Dim colCounter      As Integer
    Dim rowCounter      As Integer
    Dim labels()        As String
    Dim Label           As String
    Dim Col             As Integer
    Dim row             As Integer
    Dim msotrue
    
    '
    ' - Abre diálogo para selecionar o nome do arquivo a salvar
    ' -------------------------------------------------------------------------
    DlgSalvar.DialogTitle = "Arquivo de Exportação Excel"
    DlgSalvar.Filter = "Arquivo de Exportação (*.xls)|*.xls"
    DlgSalvar.DefaultExt = ".xls"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        MsgBox "Informe um nome de arquivo para exportação para o Excel", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
        
    Me.MousePointer = vbHourglass
    
    '
    ' - Cria o objeto Excel.Application e o atribui a XLO_XLBOOK
    ' -------------------------------------------------------------------------
    Set XLO_XLAPP = CreateObject("Excel.Application")
    
'    '
'    ' - Torna o Excel visivel
'    ' -------------------------------------------------------------------------
'    XLO_XLAPP.Application.Visible = True
    
    '
    ' - Abre o Workbook
    ' -------------------------------------------------------------------------
    If Dir(DlgSalvar.FileName) = "" Then
        Set XLO_XLBOOK = XLO_XLAPP.Workbooks.Add
    Else
        Set XLO_XLBOOK = XLO_XLAPP.Workbooks.Open(DlgSalvar.FileName)
    End If
            
    XLI_I = 0
    XLI_J = 0
    
    '
    ' - Percorre o array de SQLs, executando-os da 2a. ocorrência em diante,
    '   a primeira ocorrência (consolidada) é tratada em BuildGrid()
    ' -------------------------------------------------------------------------
    For XLI_I = LBound(XLT_SQL) To UBound(XLT_SQL)
    
        If XLI_I > LBound(XLT_SQL) Then
        
            '
            ' - Abre novo Recordset com a N ocorrência do array de SQLs
            ' -----------------------------------------------------------------
            Set XLO_RECORDSET = ConexaoRelatorio.Execute(XLT_SQL(XLI_I))
        
        End If
                
        XLI_J = XLI_J + 1
        
        '
        ' - Atribui nova planilha ao objeto XLO_XLSHEET
        ' ---------------------------------------------------------------------
        If XLI_J <= 3 Then
        
            '
            ' - As 3 primeiras planilhas são criadas por default
            ' -----------------------------------------------------------------
            Set XLO_XLSHEET = XLO_XLBOOK.Worksheets(XLI_J)
            
        Else
            
            '
            ' - Após as 3 primeiras, é necessário adicionar uma nova planilha no
            '   final do WorkBook (After:=...)
            ' -----------------------------------------------------------------
            Set XLO_XLSHEET = XLO_XLBOOK.Worksheets.Add(After:=XLO_XLBOOK.Worksheets(XLI_J - 1))
        
        End If
        
        
        '
        ' - Atribui um nome à planilha no objeto XLO_XLSHEET
        ' ---------------------------------------------------------------------
        If XLT_SHEET_LABEL(XLI_I) <> "" Then
            XLO_XLSHEET.name = XLT_SHEET_LABEL(XLI_I)
'        Else
'            XLO_XLSHEET.name = Str(XLI_J)
        End If
        
        '
        ' - Remove todo o conteúdo eventualmente utilizado na planilha ativa
        ' ---------------------------------------------------------------------
        XLO_XLSHEET.UsedRange.Clear
        
        '
        ' - Carrega Array com o label das colunas do Recordset (.Range)
        ' ---------------------------------------------------------------------
        rowCounter = XLO_RECORDSET.RecordCount
        colCounter = XLO_RECORDSET.Fields.Count
        
        labels = funGetExcelColumnNames(colCounter)
    
        '
        ' - Atribui caracteristicas gerais à planilha e prepara a
        '   planilha para receber conteúdo
        ' ---------------------------------------------------------------------
        XLO_XLSHEET.Cells.Font.name = "Tahoma"
        XLO_XLSHEET.Cells.Font.Size = 10
        XLO_XLSHEET.Range("8:8").Font.Bold = True
        
        ' ---------------------------------------------------------------------
        ' - Cabeçalho do relatório/planilha
        ' ---------------------------------------------------------------------
        
        '
        ' - Definições da célula contendo a imagem (A1)
        ' ---------------------------------------------------------------------
        With XLO_XLSHEET.Pictures.Insert(App.Path & "\qualidados144x144.jpg")
             With .ShapeRange
                  .LockAspectRatio = msotrue
                  .Width = 80
                  .Height = 80
             End With
            .Left = XLO_XLBOOK.ActiveSheet.Range("A1").Left
            .Top = XLO_XLBOOK.ActiveSheet.Range("A1").Top
            .Placement = 1
        End With
        
        XLO_XLSHEET.Range("A1:B6").MergeCells = True
        
        '
        ' - Nome da Qualidados (colunas B a P, linha 1)
        ' ---------------------------------------------------------------------
        XLO_XLSHEET.Cells(1, 3).Value = lblQualidados.Caption
        XLO_XLSHEET.Range("C1:Q1").Font.Size = 22
        XLO_XLSHEET.Range("C1:Q1").Font.Bold = True
        XLO_XLSHEET.Range("C1:Q1").MergeCells = True
        
        '
        ' - Título do relatório/planilha
        ' ---------------------------------------------------------------------
        XLO_XLSHEET.Cells(2, 3).Value = XLT_SHEET_TITLE(XLI_I)      'lblTitulo.Caption
        XLO_XLSHEET.Range("C2:Q2").Font.Size = 16
        XLO_XLSHEET.Range("C2:Q2").Font.Bold = True
        XLO_XLSHEET.Range("C2:Q2").MergeCells = True
        
        '
        ' - Filtros do relatório/planilha
        ' ---------------------------------------------------------------------
        XLO_XLSHEET.Cells(3, 3).Value = XLT_FILTRO_01(XLI_I)        'lblFiltro01.Caption
        XLO_XLSHEET.Range("C3:Q3").Font.Size = 10
        
        XLO_XLSHEET.Range("C3:Q3").MergeCells = True
        
        XLO_XLSHEET.Cells(4, 3).Value = XLT_FILTRO_02(XLI_I)        'lblFiltro02.Caption
        XLO_XLSHEET.Range("C4:Q4").Font.Size = 10
        XLO_XLSHEET.Range("C4:Q4").MergeCells = True
        
        XLO_XLSHEET.Cells(5, 3).Value = XLT_FILTRO_03(XLI_I)        'lblFiltro03.Caption
        XLO_XLSHEET.Range("C5:Q5").Font.Size = 10
        XLO_XLSHEET.Range("C5:Q5").MergeCells = True
    
        XLO_XLSHEET.Cells(6, 3).Value = XLT_FILTRO_04(XLI_I)        'lblFiltro04.Caption
        XLO_XLSHEET.Range("C6:Q6").Font.Size = 10
        XLO_XLSHEET.Range("C6:Q6").MergeCells = True
                
        ' ---------------------------------------------------------------------
        ' - Corpo do relatório/planilha, preenchimento das células da
        '   planilha, utilizando XLO_RECORDSET (ADODB.Recordset)
        ' ---------------------------------------------------------------------
        
        XLO_RECORDSET.MoveFirst                                     ' - Posiciona no primeiro registro do recordset
        row = 8
        
        '
        ' - Percorre todas as linhas (registros) do Recordset
        ' ---------------------------------------------------------------------
        While Not XLO_RECORDSET.EOF
        
            row = row + 1
            Col = 0
            
            '
            ' - Percorre todas as colunas (campos) do registro
            ' -----------------------------------------------------------------
            For Each XLO_FIELD In XLO_RECORDSET.Fields
            
                Col = Col + 1
                
                Label = labels(Col) & row
                
                If row = 9 Then
                    XLO_XLSHEET.Cells(8, Col).Value = XLO_FIELD.name    ' - Insere o cabeçalho da coluna
                End If
    
                XLO_FIELD_VALUE = XLO_FIELD.Value                       ' - Utiliza variável auxiliar para evitar alteração no resultset/recordset
                
                If IsNull(XLO_FIELD_VALUE) Then                         ' - Excel não suporta NULL, então insere ""
                    XLO_FIELD_VALUE = ""
                End If
                
                '
                ' - Trata formatação das células, conforme tipo de campo
                ' -------------------------------------------------------------
                Select Case XLO_FIELD.Type
                
                    Case 0
                        ' - Nulos ou sem conteúdo
                        '  0     adEmpty             Não especifica nenhum valor (DBTYPE_EMPTY).
                        XLO_FIELD_VALUE = ""
    
                    Case 2, 3, 4, 16, 17, 18, 19, 20, 21
                        ' - Números inteiros
                        '  2     adSmallInt          Indica um inteiro com sinal de dois bytes (DBTYPE_I2).
                        '  3     adInteger           Indica um inteiro com sinal de quatro bytes (DBTYPE_I4).
                        '  4     adSingle            Indica um valor de ponto flutuante de precisão simples (DBTYPE_R4).
                        ' 16     adTinyInt           Indica um inteiro com sinal de um byte (DBTYPE_I1).
                        ' 17     adUnsignedTinyInt   Indica um inteiro não assinado de um byte (DBTYPE_UI1).
                        ' 18     adUnsignedSmallInt  Indica um inteiro não assinado de dois bytes (DBTYPE_UI2).
                        ' 19     adUnsignedInt       Indica um inteiro não assinado de quatro bytes (DBTYPE_UI4).
                        ' 20     adBigInt            Indica um inteiro com sinal de oito bytes (DBTYPE_I8).
                        ' 21     adUnsignedBigInt    Indica um inteiro não assinado de oito bytes (DBTYPE_UI8).
                        XLO_XLSHEET.Range(Label).NumberFormat = "###,###,##0"
    
                    Case 5, 6
                        ' - Números com decimais
                        '  5     adDouble            Indica um valor de ponto flutuante de precisão dupla (DBTYPE_R8).
                        '  6     adCurrency          Indica um valor de moeda (DBTYPE_CY). Conversor de Moedas é um número de ponto fixo com quatro dígitos à direita do ponto decimal. Ele é armazenado em um inteiro com sinal de oito bytes dimensionado por 10.000.
                        XLO_XLSHEET.Range(Label).NumberFormat = "###,###,###,##0.00"
    
                    Case 8, 129, 130, 200, 201, 202, 203
                        ' - Cadeia de caracteres, reforça tratamento de Strings para células com números
                        '  8     adBSTR              Indica uma cadeia de caracteres (Unicode) terminada em nulo (DBTYPE_BSTR).
                        '129     adChar              Indica um valor de cadeia de caracteres (DBTYPE_STR).
                        '130     adWChar             Indica uma cadeia de caracteres Unicode terminada em nulo (DBTYPE_WSTR).
                        '200     adVarChar           Indica um valor de cadeia de caracteres.
                        '201     adLongVarChar       Indica um valor de cadeia de caracteres longa.
                        '202     adVarWChar          Indica uma cadeia de caracteres Unicode terminada em nulo.
                        '203     adLongVarWChar      Indica um longo valor de cadeia de caracteres Unicode terminada em nulo.
                        XLO_FIELD_VALUE = "'" & XLO_FIELD_VALUE
    
                    Case 14, 131, 139
                        ' - Números com inteiros e decimais fixos ("#" * <nº inteiros - 1> + "0." + "0" * <nº decimais>)
                        ' 14     adDecimal           Indica um valor numérico exato com precisão e escala fixas (DBTYPE_DECIMAL).
                        '131     adNumeric           Indica um valor numérico exato com precisão e escala fixas (DBTYPE_NUMERIC).
                        '139     adVarNumeric        Indica um valor numérico.
                        XLO_XLSHEET.Range(Label).NumberFormat = String$(XLO_FIELD.Precision - XLO_FIELD.NumericScale - 1, "#") & "0." & String$(XLO_FIELD.NumericScale, "0")
    
                End Select
                            
                XLO_XLSHEET.Cells(row, Col).Value = XLO_FIELD_VALUE
                
            Next
    
            XLO_RECORDSET.MoveNext                                          ' - Posiciona no próximo registro do recordset
        
        Wend
        
        XLO_XLSHEET.Range("A:" & labels(UBound(labels))).Columns.AutoFit    ' - Corrige automaticamente o tamanho das colunas preenchidas
        
    Next
    
    ' -------------------------------------------------------------------------
    ' - Finalização da operação, ativa a 1a. planilha
    ' -------------------------------------------------------------------------
    XLO_XLBOOK.Worksheets(1).Activate
        
    '
    ' - Salva a planilha e libera o Excel
    ' -------------------------------------------------------------------------
    XLO_XLBOOK.SaveAs DlgSalvar.FileName
    XLO_XLBOOK.Close True
    XLO_XLAPP.Application.Quit
    
    '
    ' - Libera o espaço de memória utilizado na interface
    ' -------------------------------------------------------------------------
    Set XLO_XLSHEET = Nothing
    Set XLO_XLBOOK = Nothing
    Set XLO_XLAPP = Nothing
    Set XLO_FIELD = Nothing
    Set XLO_RECORDSET = Nothing
  
    Me.MousePointer = vbDefault
    
    MsgBox "Exportação Realizada com Sucesso!", vbInformation, "Informação"
    
    Unload Me

End Sub

Private Sub Form_Load()

    '
    ' - Ajustar a Tela à resolução do monitor
    ' -------------------------------------------------------------------------
    Me.Top = 0
    Me.Height = Resolucaoy - 1000
    Me.Width = ResolucaoX - 60
    Me.Left = 5
    Me.TDBGrid1.Top = 2460
    Me.TDBGrid1.Left = 240
    Me.TDBGrid1.Width = Me.Width - 400
    Me.TDBGrid1.Height = Me.Height - Me.TDBGrid1.Top - Me.CmdExportar.Height - 100
    Me.CmdExportar.Top = Me.Height - Me.CmdExportar.Height + 50
    Me.CmdExportar.Left = 240 + (Me.TDBGrid1.Width - Me.CmdExportar.Width - Me.CmdCancelar.Width - 100) / 2
    Me.CmdCancelar.Top = Me.Height - Me.CmdCancelar.Height + 50
    Me.CmdCancelar.Left = Me.CmdExportar.Left + Me.CmdExportar.Width + 100
    
    Me.WindowState = vbMaximized
    
End Sub
