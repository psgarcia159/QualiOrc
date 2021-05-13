VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form TelaPadrao 
   Caption         =   "Tabela Padrão / Descrição e Código"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   8910
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   HelpContextID   =   1080
   Icon            =   "TelaPadrao.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4545
   ScaleWidth      =   8910
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   405
      Left            =   6975
      Top             =   3510
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   714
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
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "TelaPadrao.frx":0442
      Height          =   3975
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   7011
      _Version        =   393216
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         AllowRowSizing  =   -1  'True
         AllowSizing     =   -1  'True
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   7020,284
         EndProperty
      EndProperty
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   585
      Left            =   120
      TabIndex        =   1
      Top             =   3945
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
      _ExtentY        =   1032
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton Botao_Ret 
         Caption         =   "&Sair"
         Height          =   330
         Left            =   7500
         TabIndex        =   7
         Top             =   165
         Width           =   1005
      End
      Begin VB.CommandButton Botao_Imp 
         Caption         =   "Im&primir"
         Height          =   330
         Left            =   6045
         TabIndex        =   6
         Top             =   165
         Width           =   1035
      End
      Begin VB.CommandButton Botao_Ord 
         Caption         =   "&Ordem"
         Height          =   330
         Left            =   4530
         TabIndex        =   5
         Top             =   165
         Width           =   1065
      End
      Begin VB.CommandButton Botao_Fil 
         Caption         =   "Se&leções"
         Height          =   330
         Left            =   3000
         TabIndex        =   4
         Top             =   165
         Width           =   1035
      End
      Begin VB.CommandButton Botao_Rem 
         Caption         =   "&Excluir"
         Height          =   330
         Left            =   1545
         TabIndex        =   3
         Top             =   165
         Width           =   1035
      End
      Begin VB.CommandButton Botao_Ins 
         BackColor       =   &H00000000&
         Caption         =   "&Inserir"
         Height          =   330
         Left            =   150
         TabIndex        =   2
         Top             =   165
         Width           =   975
      End
   End
End
Attribute VB_Name = "TelaPadrao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim PosReg As Variant      'Posicão do registro atual
Dim Campos_Obrig As String 'Texto que informa os campos obrigatórios
Dim CurRow As Single       'Linha clicada na tabela

Dim Cod_Chave As String    'Código Chave da tabela
Dim Campo_Chave As String  'Campo Chave da Tabela
Dim Nome_Banco As String   'Nome do Banco de Dados
Dim Nome_Tabela As String  'Nome da tabela ativa
Dim Cod_automatico As Boolean 'Determina se o código é automático (0 - false ,1 - true)
Dim Nome_Tab_Ult As String 'Nome da tabela de últimos para codigo automático
Dim Nome_Campo_Ultimos As String 'Campo da tabela de últimos para codigo automático
Dim Tam_Campo_Ultimos As Integer 'Tamanho do campo de últimos
Dim Pos_Campo_Chave As Integer   'Posicao do campo chave no truegrid
Dim Titulo_Janela As String  'Nome do título da janela
Dim Tipos() As String * 1
Dim VetorPainel() As Variant  'Define os dados necessários para preencher o painel de inserção/alteração

'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem



Sub TelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Property Let Campo_Tab_Ultimos(Campo As String)
    Nome_Campo_Ultimos = Campo
End Property

Property Let Chave_Automatico(Automatico As Integer)
    Cod_automatico = Automatico
End Property


Property Let Nome_Tab_Ultimos(Tabela As String)
    Nome_Tab_Ult = Tabela
End Property


Property Let Posicao_Chave(Posicao As Integer)
    Pos_Campo_Chave = Posicao
End Property

Property Let Tamanho_Chave(Tamanho As Integer)
    Tam_Campo_Ultimos = Tamanho
End Property

Property Let Titulo(Nome As String)
    Titulo_Janela = Nome
End Property

Property Let Dados_do_Truegrid(ByRef Matriz As Variant)
    Dim a As Integer
    Dim cols As Variant
    Dim Col0, Col1 As Variant



   Set cols = DataGrid1.Columns

'   Set cols = TrueGrid1.Columns
    
    cols(0).Visible = True
    cols(1).Visible = True

    'TDBGrid1.ClearFields   'Limpa LayOut de coluna para preenchimento em RunTime

    Set Col0 = cols(0)
    Set Col1 = cols(1)

'    TDBGrid1.Columns. = 0
    For a = 0 To UBound(Matriz, 2)
        cols(a).DataField = Matriz(1, a)
        cols(a).Caption = Matriz(2, a)
'        cols(a).DataWidth = Matriz(3, a)
        cols(a).Width = Matriz(4, a)
        cols(a).Visible = Matriz(5, a)
        cols(a).Button = Matriz(6, a)
        cols(a).NumberFormat = Matriz(7, a)
         ' Usar alinhamento padrão
        'Para identificar a ordem de apresentação dos dados
'        cols(a).HeadAlignment = dbgLeft
'        cols(a).Alignment = dbgLeft

        ReDim Preserve Tipos(a) As String * 1
        Tipos(a) = Matriz(8, a)
    Next

    'TDBGrid1.ReBind

End Property

Property Let Banco_de_Dados(Banco As String)
    Nome_Banco = Banco
End Property

Property Let Nome_da_Tabela(Nome As String)
    Nome_Tabela = Nome
End Property


Private Sub Botao_Fil_Click()
   Dim CurCol As Integer    'Indica o número da coluna corrente filtrada
   Dim VCol(30) As Integer  'Guarda o número das colunas filtradas
   Dim NumCols As Integer   'Indica o número de colunas filtradas
   Dim cont As Integer, X As Integer
   Dim temp As Integer
    
    DesabilitaBotoes
    
    Set Formulario = TelaPadrao
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        'Criar um vetor com as colunas filtradas
        NumCols = 0
        For cont = 0 To DataGrid1.Columns.Count - 1
'            If DataGrid1.Columns(cont).HeadFont.Italic Then
             If DataGrid1.Columns(cont).Caption = "*** " + DataGrid1.Columns(cont).Caption + " ***" Then 'Se a coluna estiver filtrada
                NumCols = NumCols + 1
                VCol(NumCols) = cont
            End If
        Next
        
        CurCol = DataGrid1.ColContaining(X)   'A variável "curcol" contém o numero da coluna clicada
        
        Adodc1.Refresh
        ContaReg Adodc1
        TelaPadrao.Dados_do_Truegrid = Vetor
        
        For cont = 1 To NumCols
            DataGrid1.Columns(VCol(cont)).Caption = "   " + DataGrid1.Columns(VCol(cont)).Caption + "    " 'Muda fonte do cabeçalho da coluna
        Next
'        TDBGrid1.Columns(CurCol).HeadFont.Italic = False 'Muda fonte do cabeçalho da coluna
    End If
    
    HabilitaBotoes
    If TabelaVazia(Adodc1) Then
       Botao_Rem.Enabled = False
       Botao_Ord.Enabled = False
       Botao_Imp.Enabled = False
    End If
    DataGrid1.SetFocus
'    DataGrid1.SelBookmarks
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub Botao_Imp_Click()
    DesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    TelaPadrao.MousePointer = vbHourglass

    Select Case TelaPadrao.Caption
        Case "Tabela de Áreas"
            ListagemDescricao "Areas"

        Case "Tabela de Assuntos"
            ListagemDescricao "Assuntos"
        
        Case "Tabela de Autores"
            ListagemDescricao "Autores" '
            
        Case "Tabela de Classes"
            ListagemDescricao "Classes"
        
        Case "Tabela de Equipamentos"
            ListagemDescricao "Equipamentos"
        
        Case "Tabela de Fabricantes/Projetistas"
            ListagemFabProj
        
        Case "Tabela de Formatos"
            ListagemDescricao "Formatos"
            
        Case "Tabela de Grupos"
            ListagemDescricao "Grupos"

        Case "Tabela de Motivos"
            ListagemDescricao "Motivos"
        
        Case "Tabela de Operações"
            ListagemDescricao "Operacoes"
        
        Case "Tabela de Origens"
            ListagemDescricao "Origens"
        
        Case "Tabela de Palavras"
            ListagemDescricao "Palavras"
        
        Case "Tabela de Status"
             ListagemDescricao "Status"
        
        Case "Tabela de Classificação de Documentos"
             ListagemDescricao "TipoDoc"
        
        Case "Tabela de Tipos"
              ListagemDescricao "Tipos"
        
        Case "Tabela de Unidades"
              ListagemDescricao "Unidades"
              
        Case "Tabela de Usuários"
               ListagemUsuarios
               
    End Select
    MdiPrincipal.MousePointer = vbDefault
    TelaPadrao.MousePointer = vbDefault
    HabilitaBotoes
End Sub

Private Sub Botao_Imp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub Botao_Ins_Click()
    Dim OrdemRotina As String

    Select Case TelaPadrao.Caption
        Case "Tabela de Históricos"
            OrdemRotina = "13"
    End Select

    
    Dim Houve_Erro As Integer  'Indica se Houve Erro
'    Dim Posicao As Variant
    
'    If Botao_Ins.Caption = "&Inserir" Then
'        If Not Verifica_Permissao("TelaPadrao", OrdemRotina) Then Exit Sub
'    End If

    Houve_Erro = False
    
    On Error GoTo RotuloErro        'Habilita a rotina de erro
    
    If Botao_Ins.Caption = "&Inserir" Then 'Inicia a inclusão de um novo registro
                
        DesabilitaBotoes
        Botao_Ins.Caption = "&Gravar"
        Botao_Rem.Caption = "&Cancelar"
        Botao_Ins.Enabled = True
        Botao_Rem.Enabled = True
        
        DataGrid1.AllowAddNew = True
        DataGrid1.AllowDelete = False
        
        Adodc1.Recordset.AddNew
        
        DataGrid1.Scroll 0, DataGrid1.ApproxCount
        DataGrid1.row = DataGrid1.VisibleRows - 1
        DataGrid1.SetFocus
        DataGrid1.col = 0

'        If Cod_automatico = True Then
'            Adodc1.Recordset(Campo_Chave) = Cod_Chave
''            QFields(Data1, Campo_Chave) = Cod_Chave
'        End If
'
'        DataGrid1.Columns(Pos_Campo_Chave - 1).Text = Cod_Chave

    Else  'Clicou em Gravar
    
        'Coloca no modo de edição quando for necessário
'        If Adodc1.Recordset.EditMode = adEditNone Then
'            'Adodc1.Recordset.Edit
'        End If

        If Not Houve_Erro Then
            Adodc1.Recordset.Update 'Faz as alterações no Banco de Dados
        End If
        
        If Houve_Erro Then     'Se Houve Erro
          
            Botao_Ins.Enabled = True
            Botao_Rem.Enabled = True
            Botao_Ins.Caption = "&Gravar"
            Botao_Rem.Caption = "&Cancelar"
            HabilitaBotoes
            
            DataGrid1.SetFocus
            
            Exit Sub
            
       End If
           
        Quantid = Quantid + 1
        MdiPrincipal.BarraStatus.Panels(2).Text = Str(Quantid) + "/" + Str(Quantid)
        DataGrid1.Refresh
        
        HabilitaBotoes
        
        Botao_Ins.Caption = "&Inserir"
        Botao_Rem.Caption = "&Excluir"
    
    
        DataGrid1.col = 0
        DataGrid1.AllowAddNew = False
        DataGrid1.SetFocus
        
    End If
    Exit Sub

RotuloErro:

    DesabilitaBotoes
    Houve_Erro = True
    Select Case TrataErros(ComMensagem)
    
      Case 3000
         MsgBox Campos_Obrig + " são obrigatórios", 48, "ERRO"
          Resume Next

      Case ErrChaveDuplicada
            Resume Next
            
      Case ErrRegistroExcluido
            Adodc1.Refresh
            Resume Next
            
      Case 3200
         MsgBox "Código não pode ser alterado pois existem outras tabelas vinculadas a ele.", 64, "ERRO"
          Resume Next
          
      Case Else
       '  Trata_Erro Err, ""
          Resume Next
          
    End Select
    
End Sub


Private Sub Botao_Ins_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Botao_Ins.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub

Private Sub Botao_Ord_Click()
    DesabilitaBotoes
    
    Set Formulario = TelaPadrao
    TelaValoresGlobais "P"
    TelaOrdem.Show 1
    TelaValoresGlobais "G"
    TelaPadrao.Dados_do_Truegrid = Vetor

    HabilitaBotoes

    DataGrid1.SetFocus
End Sub

Private Sub Botao_ord_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub Botao_Rem_Click()
    Dim OrdemRotina As String

    Select Case TelaPadrao.Caption
        Case "Tabela de Historicos"
            OrdemRotina = "13"
    End Select
    
    Dim opcao As Integer
    Dim Houve_Erro As Integer

    Houve_Erro = False
    If Botao_Rem.Caption = "&Cancelar" Then     'O botão ativo é o "cancelar"
       DataGrid1.CurrentCellModified = False
       DataGrid1.EditActive = False
       DataGrid1.DataChanged = False
       DataGrid1.AllowAddNew = False
'       TDBGrid1.AllowDelete = True
              
       HabilitaBotoes
       
       Botao_Ins.Caption = "&Inserir"
       Botao_Rem.Caption = "&Excluir"
       
       If TabelaVazia(Adodc1) = True Then
          Botao_Rem.Enabled = False
          Botao_Imp.Enabled = False
          Botao_Ord.Enabled = False
       End If
       
        DataGrid1.Refresh
    Else        'Botão ativo é o "Excluir"
    
       DesabilitaBotoes
       
       opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
       
       If opcao = 1 Then  'Confirma exclusão
          On Error GoTo RotuloErro
'          TDBGrid1.AllowDelete = True
          DataGrid1.AllowDelete = True
          Adodc1.Recordset.Delete
          On Error GoTo TrataErro
          If Houve_Erro = False Then
             DataGrid1.Refresh
             Quantid = Quantid - 1
             MdiPrincipal.BarraStatus.Panels(2).Text = Str(Quantid) + "/" + Str(Quantid)
             If ContFil <> 0 Then
                ContaReg Adodc1
             End If
             Adodc1.Recordset.MoveFirst
             'QMovefirst Data1
          End If
          
          DataGrid1.Refresh
'          Adodc1.Recordset.Requery
          'TDBGrid1.Refresh
          'QRequery Data1
          HabilitaBotoes
          
          If TabelaVazia(Adodc1) = True Then
             Botao_Rem.Enabled = False
             Botao_Imp.Enabled = False
             Botao_Ord.Enabled = False
          End If
          
       Else 'Caso a exclusão não seja confirmada
          HabilitaBotoes
       End If
       
       
    End If
    
    DataGrid1.AllowAddNew = False
    DataGrid1.SetFocus
    DataGrid1.col = 0
    
    Exit Sub
    
RotuloErro:
    Houve_Erro = True
    TrataErros (ComMensagem)
    Resume Next
    
TrataErro:
    If Err.Number = NumberTravaRegistro And Err.Description = DescriptionTravaRegistro Then
        If MsgBox("O registro está sendo alterado por outro usuário. Deseja tentar novamente?", vbCritical + vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            Resume
        Else
            Resume RotuloErro
        End If
    ElseIf Err.Number = NumberRegistroExcluido And Err.Description = DescriptionRegistroExcluido Then
        MsgBox "Este registro foi excluído por outro usuário!", vbCritical, "ATENÇÃO"
        Adodc1.Refresh
        Dados_do_Truegrid = Vetor
        TelaPadrao.MousePointer = vbDefault
    Else
        TrataErros (ComMensagem)
        Resume RotuloErro
    End If
    
End Sub



Private Sub Botao_Rem_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Botao_Ins.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub Botao_Ret_Click()
    Unload Me
End Sub

Private Sub Botao_Ret_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub

'Private Sub Carrega_dados()
'
'    'Carrega os Valores da Tabela Atual.
'
'    Campos_Obrig = "Todos os campos "
'    Set Formulario = TelaPadrao
'    TelaPadrao.Caption = Titulo_Janela
'    TabelaAtiva = Nome_Tabela
'    filtra_especial = False
'    Filtrou = False
'    Tem_Filtro = False
'
'    'O FiltroOrig e Ordem foram criados em CriaTelaPadrao
'
'    'Inicializa o Data Control.
'    ConectarControleDados Data1, FiltroOrig + " ORDER BY " + Ordem, Dinamico
'
'    Quantid = 0
'    If Not QEOF(Data1) Then
'       QMoveLast Data1
'       Quantid = QRecordCount(Data1)
'    End If
'
'    MdiPrincipal.BarraStatus.Panels(2).Text = Str(Quantid) + "/" + Str(Quantid)
'
'    If Quantid <> 0 Then
'       QMoveFirst Data1
'    End If
'
'    'Inicializa o número de Filtros e o array de Filtros.
'    ContFil = 0
'    ReDim Filtros(3, 0)
'
'    'Inicializa o número de Ordens e o vetor de ordens
'    ConTelaOrdem = 1
'    ReDim Ordens(1) As Integer
'    Ordens(1) = 1
'
'End Sub


Property Let Nome_Campo_Chave(Codigo As String)
    Campo_Chave = Codigo
End Property

Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    Botao_Ins.Enabled = False
    Botao_Rem.Enabled = False
    Botao_Fil.Enabled = False
    Botao_Ret.Enabled = False
    Botao_Imp.Enabled = False
    Botao_Ord.Enabled = False
End Sub

Private Sub Data1_Error(DataErr As Integer, Response As Integer)
    
    Select Case TrataErros(ComMensagem)
        Case ErrChaveDuplicada
            Response = False
        Case ErrRegistroExcluido
           'CancelDisplay = True
            Response = False
            Botao_Ins.Caption = "&Inserir"
            Botao_Rem.Caption = "&Excluir"
            HabilitaBotoes
        Case ErrExclusaoRelacionamento
             Response = False
    End Select

End Sub

Private Sub DataGrid1_AfterInsert()
    If Cod_automatico = True Then
        Guarda_Ultimo
    End If
    Adodc1.Recordset.MoveLast
    
    DataGrid1.AllowAddNew = False
    DataGrid1.Refresh
    
    Botao_Ins.Caption = "&Inserir"
    Botao_Rem.Caption = "&Excluir"
       
    HabilitaBotoes
    
    DataGrid1.col = 0
    DataGrid1.AllowAddNew = False
    DataGrid1.SetFocus

End Sub

Private Sub DataGrid1_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
     DesabilitaBotoes
     Botao_Ins.Enabled = True
     Botao_Rem.Enabled = True
     Botao_Ins.Caption = "&Gravar"
     Botao_Rem.Caption = "&Cancelar"

End Sub

Private Sub DataGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    Select Case Tipos(ColIndex)
    Case "D"
         If VerificaData(OldValue) = False Then
            Cancel = True
        End If
    End Select
End Sub

Private Sub DataGrid1_BeforeInsert(Cancel As Integer)
      If Cod_automatico = True Then
            Pega_Ultimo
        End If
End Sub



Private Sub DataGrid1_Error(ByVal DataError As Integer, Response As Integer)
    Select Case TrataErros(ComMensagem)
        Case ErrRegistroExcluido
            Adodc1.Refresh
            Botao_Ins.Caption = "&Inserir"
            Botao_Rem.Caption = "&Excluir"
            HabilitaBotoes
    End Select
    
    Response = False
End Sub

Private Sub DataGrid1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   Dim CurCol As Integer    'Indica o número da coluna corrente filtrada
   Dim VCol(30) As Integer  'Guarda o número das colunas filtradas
   Dim NumCols As Integer   'Indica o número de colunas filtradas
   Dim cont As Integer
    
    
    NumCols = 0
    If Button = 2 Then  'Verifica se o botão da direita foi pressionado
       If TabelaVazia(Adodc1) Then       'Verifica se tabela está vazia
          Exit Sub
       End If
        
       Set Formulario = TelaPadrao
       TelaValoresGlobais "P"
        
       'Criar um vetor com as colunas filtradas
       For cont = 0 To DataGrid1.Columns.Count - 1
            If DataGrid1.Columns(cont).Caption = TrataCabecalho(DataGrid1.Columns(cont).Caption) + "*" Then
                NumCols = NumCols + 1
                VCol(NumCols) = cont
            End If
       Next
       'Atribue às coordenadas X e Y da tabela os valores onde o mouse está posicionado
       'TDBGrid1.PointX = X
       'TDBGrid1.PointY = Y

       CurCol = DataGrid1.ColContaining(X)   'A variável "curcol" contém o numero da coluna clicada
       If CurCol >= 0 Then 'Corresponde a um campo qualquer da tabela
          DataGrid1.col = CurCol

          If (DataGrid1.Columns(CurCol).Caption) = (TrataCabecalho(DataGrid1.Columns(CurCol).Caption) + "*") Then
             MsgBox "Campo já se encontra filtrado", 32, "ERRO"
             Exit Sub
          End If

          TipoVar = Tipos(CurCol)
          DesabilitaBotoes
          If TipoVar = "T" Then 'Tipo texto
             FiltroCaracter.Label2.Caption = DataGrid1.Columns(CurCol).Caption
             FiltroCaracter.ControleDados() = Adodc1
             FiltroCaracter.Grid() = DataGrid1
             FiltroCaracter.Show 1
          Else    'Data ou numero
             FiltroNumerico.Label2.Caption = DataGrid1.Columns(DataGrid1.col).Caption
             FiltroNumerico.ControleDados() = Adodc1
             FiltroNumerico.Grid() = DataGrid1
             FiltroNumerico.Show 1
          End If

          If Filtrou = True Then
             ContaReg Adodc1
             TelaPadrao.Dados_do_Truegrid = Vetor
             DataGrid1.Columns(CurCol).Caption = TrataCabecalho(DataGrid1.Columns(CurCol).Caption) + "*"
             
             For cont = 1 To NumCols
                DataGrid1.Columns(VCol(cont)).Caption = DataGrid1.Columns(VCol(cont)).Caption + "*" 'Muda fonte do cabeçalho da coluna
             Next
          End If

          HabilitaBotoes
          If TabelaVazia(Adodc1) = True Then
             Botao_Rem.Enabled = False 'Desabilita o botão Excluir
             Botao_Imp.Enabled = False
             Botao_Ord.Enabled = False
          End If
       End If
       TelaValoresGlobais "G"
    End If
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Adodc1.Recordset.EditMode <> adEditAdd Then
        If LastRow <> DataGrid1.Bookmark Then
            'TdbGrid1.Refresh
            Botao_Ins.Caption = "&Inserir"
            Botao_Rem.Caption = "&Excluir"
    
            HabilitaBotoes
    
            DataGrid1.col = 0
            DataGrid1.AllowAddNew = False
        '    TDBGrid1.AllowDelete = True
            DataGrid1.SetFocus
        End If
    End If
End Sub

Private Sub Form_Activate()
    Set Formulario = TelaPadrao
    
    If Not PrimeiraVez Then
        TelaValoresGlobais "P"
    End If

    PrimeiraVez = False
End Sub

Private Sub Form_Load()
    Set Formulario = TelaPadrao
    
    ManutencaoJanelasAtivas "I", "TelaPadrao"
    
    Call AjustaTela
    
    TelaPadrao.Caption = Titulo_Janela
    
    'Associa um banco de dados à tabela
    CarregaDados Adodc1, Nome_Tabela, Ordem, "Todos os campos", FiltroOrig
    
    HabilitaBotoes
    
    TelaPadrao.MousePointer = vbDefault

    If TabelaVazia(Adodc1) Then
       Botao_Rem.Enabled = False
       Botao_Imp.Enabled = False
       Botao_Ord.Enabled = False
    End If
    
    TelaValoresGlobais "G"
    PrimeiraVez = True
End Sub

Private Sub Guarda_Ultimo()
    Dim tb_ultimos As Object
    
    QOpenRecordset tb_ultimos, "select * from " & Nome_Tab_Ult, Dinamico
    If tb_ultimos.EOF Then
       tb_ultimos.AddNew
       
       QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos) = Right$("001", Tam_Campo_Ultimos)
    Else
'       tb_ultimos.Edit
       If IsNull(QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos)) Then
          QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos) = Right$("001", Tam_Campo_Ultimos)
       Else
          QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos) = Cod_Chave
       End If
    End If
    tb_ultimos.Update
    tb_ultimos.Close
End Sub

Private Sub HabilitaBotoes()

    'Objetivo: Habilita os Botões da Tela
    Botao_Ins.Enabled = True
    Botao_Rem.Enabled = True
    Botao_Ret.Enabled = True
    Botao_Imp.Enabled = True
    Botao_Ord.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub

Private Sub Pega_Ultimo()
   Dim tb_ultimos As Object
    
    QOpenRecordset tb_ultimos, "select * from " & Nome_Tab_Ult, Dinamico

    If tb_ultimos.EOF Then
       Cod_Chave = Right$("0000000001", Tam_Campo_Ultimos)
    Else

       If IsNull(QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos)) Then
          Cod_Chave = Right$("0000000001", Tam_Campo_Ultimos)
       Else
          Cod_Chave = Right$(Format$(Val(QRecordsetFields(tb_ultimos, Nome_Campo_Ultimos)) + 1, "0000000000"), Tam_Campo_Ultimos)
       End If
    End If
    tb_ultimos.Close
End Sub

Private Sub Form_Unload(Cancel As Integer)

    ManutencaoJanelasAtivas "R", "TelaPadrao"

    MdiPrincipal.BarraStatus.Panels(2).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub VSElastic1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
End Sub

