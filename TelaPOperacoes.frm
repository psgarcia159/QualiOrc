VERSION 5.00
Begin VB.Form TelaPOperacoes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Calculo de operações"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   12240
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Voltar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4200
      Width           =   1095
   End
   Begin VB.CommandButton CmdIncluir 
      Caption         =   "&Incluir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10680
      TabIndex        =   11
      Top             =   1320
      Width           =   1095
   End
   Begin VB.TextBox TxtTituloDescricao 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1800
      TabIndex        =   10
      Top             =   480
      Width           =   9975
   End
   Begin VB.TextBox TxtTituloCodigo 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   480
      TabIndex        =   9
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton CmdSalvar 
      Caption         =   "&Salvar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4200
      Width           =   1095
   End
   Begin VB.CommandButton CmdLimpar 
      Caption         =   "&Limpar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4200
      Width           =   1095
   End
   Begin VB.TextBox TxtEquacaoFinal 
      Height          =   2055
      Left            =   480
      TabIndex        =   6
      Top             =   1920
      Width           =   11295
   End
   Begin VB.TextBox TxtNumero 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   9240
      MaxLength       =   16
      TabIndex        =   4
      Top             =   1320
      Width           =   975
   End
   Begin VB.ComboBox CmbOperadores 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6960
      TabIndex        =   1
      Top             =   1320
      Width           =   1815
   End
   Begin VB.ComboBox CmbContas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   480
      TabIndex        =   0
      Top             =   1320
      Width           =   6015
   End
   Begin VB.Label Label2 
      Caption         =   "Numeral"
      Height          =   255
      Left            =   9240
      TabIndex        =   5
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Operadores"
      Height          =   255
      Left            =   6960
      TabIndex        =   3
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Label LbContas 
      Caption         =   "Contas Sintéticas Anterior"
      Height          =   255
      Left            =   480
      TabIndex        =   2
      Top             =   1080
      Width           =   3255
   End
End
Attribute VB_Name = "TelaPOperacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim contaSelecionado As String
Dim codigoSelecionado As String
Dim operadorSelecionado As String
Dim numeralSelecionado As String
Dim codigoPai As String
Dim chavePai As Integer
Dim ultimaOpcao As Integer


Public Sub SubEnviaCodigo(Codigo As String, Chave As Integer)
    Dim Tb_Operadores As ADODB.Recordset
    Dim cd_estruturado As String
    Dim cd_codigo As String
    Dim tx_descricao As String
    ' campos recebidos por parametro
    ' codigo da conta a ser programada
    codigoPai = Codigo
    ' chave da conta a ser programada
    chavePai = Chave
    SubVerificaConta (chavePai)
    ' Identificacao da conta capturado do formulario anterior
    cd_codigo = Str(TelaPAlternativos.Adodc1.Recordset.Fields("pldi_cd_codigo"))
    SubQOpenRecordset Tb_Operadores, "SELECT * FROM ConsORCItensPlanoAlternativo WHERE pldi_cd_codigo = " & cd_codigo & " AND itpd_tx_tipo = 'S'", Estatico

    If Tb_Operadores.EOF Then
        MsgBox "Não existem registros", vbInformation, "Erro de pesquisa"
    Else
        Dim cont As Integer
        cont = 0
        While Not Tb_Operadores.EOF
            cd_estruturado = Tb_Operadores("itpd_cd_estruturado").Value
            ' carga na Combo apenas as contas sinteticas anteriores a conta em questão
            If cd_estruturado < codigoPai Then
                tx_descricao = Tb_Operadores("itpd_tx_descricao").Value
                cont = cont + 1
                CmbContas.AddItem cd_estruturado & " : " & tx_descricao
                CmbContas.ItemData(CmbContas.NewIndex) = cont
            End If
            Tb_Operadores.MoveNext
        Wend
        TelaPOperacoes.Show
    End If
End Sub

Public Sub SubVerificaConta(Codigo As Integer)

    Dim Tb_Operadores As ADODB.Recordset
    Dim programacao As String
    programacao = ""
    
    SubQOpenRecordset Tb_Operadores, "SELECT * FROM ItensPDiversos_Formula WHERE itpd_cd_item = " & Codigo, Estatico


    If Tb_Operadores.EOF Then
        TxtEquacaoFinal.Text = ""
    Else
        While Not Tb_Operadores.EOF
            TxtEquacaoFinal.Text = Tb_Operadores("itpf_formula_tx").Value
            Tb_Operadores.MoveNext
        Wend
        ' MsgBox "Esta conta já está programada. Para altera-la, clique no botão Limpar e refaça a fórmula da mesma", vbInformation, "Aviso"
    End If
End Sub

Private Sub CmdIncluir_Click()
    ' ******************** Inicializando variaveis temporarias ***********************
    contaSelecionado = ""
    codigoSelecionado = ""
    operadorSelecionado = ""
    numeralSelecionado = ""
    Dim output() As String
    contaSelecionado = CmbContas.Text
    ' ******************** capturando codigo da conta a ser programada ***************
    If contaSelecionado <> "" Then
        output = Split(contaSelecionado, " : ")
        codigoSelecionado = output(0)
    End If
    
    ' ******************** alimentando variaveis temporárias *************************
    operadorSelecionado = CmbOperadores.Text
    numeralSelecionado = TxtNumero.Text
    
    ' ******************** Críticas de preenchimento dos operadores ******************
    If (codigoSelecionado = "" And operadorSelecionado = "" And numeralSelecionado = "") Then
        MsgBox "É preciso preencher uma opção", vbInformation, "Erro de inclusão"
        CmbContas.Text = ""
        CmbOperadores.Text = ""
        TxtNumero.Text = ""
        Exit Sub
    End If
    Dim contador As Integer
    contador = 0
    If (codigoSelecionado <> "") Then
        codigoSelecionado = "[" & codigoSelecionado & "]"
        contador = contador + 1
    End If
    If (operadorSelecionado <> "") Then
        contador = contador + 1
    End If
    If (numeralSelecionado <> "") Then
        numeralSelecionado = "@" & numeralSelecionado
        contador = contador + 1
    End If
    If contador > 1 Then
        MsgBox "Selecione uma opção por vez", vbInformation, "Erro de inclusão"
        CmbContas.Text = ""
        CmbOperadores.Text = ""
        TxtNumero.Text = ""
        Exit Sub
    End If
    If TxtEquacaoFinal.Text = "" And operadorSelecionado <> "" Then
        MsgBox "Esta opção exige uma Conta ou Numeral antes dele", vbInformation, "Erro de inclusão"
        CmbContas.Text = ""
        CmbOperadores.Text = ""
        TxtNumero.Text = ""
        Exit Sub
    End If
    
    If codigoSelecionado <> "" Then
        If ultimaOpcao = 1 Or ultimaOpcao = 3 Then  '  Conta precisa ser inicio ou depois de operador
            MsgBox "Sequência de opção inválida", vbInformation, "Erro de inclusão"
            CmbContas.Text = ""
            CmbOperadores.Text = ""
            TxtNumero.Text = ""
            Exit Sub
        End If
    End If
    
    If operadorSelecionado <> "" Then
        If ultimaOpcao = 0 Or ultimaOpcao = 2 Then  '  Operador não pode ser inicio nem depois de operador
            MsgBox "Sequência de opção inválida", vbInformation, "Erro de inclusão"
            CmbContas.Text = ""
            CmbOperadores.Text = ""
            TxtNumero.Text = ""
            Exit Sub
        End If
    End If
    
    If numeralSelecionado <> "" Then
        If ultimaOpcao <> 2 Then  '  Numeral so pode vir depois de operador
            MsgBox "Sequência de opção inválida", vbInformation, "Erro de inclusão"
            CmbContas.Text = ""
            CmbOperadores.Text = ""
            TxtNumero.Text = ""
            Exit Sub
        End If
    End If
    
    ' ******************** montagem da string     ***********************
    If TxtEquacaoFinal.Text = "" Then
        TxtEquacaoFinal.Text = codigoSelecionado & operadorSelecionado & numeralSelecionado
    Else
        TxtEquacaoFinal.Text = TxtEquacaoFinal.Text & ";" & codigoSelecionado & operadorSelecionado & numeralSelecionado
    End If
    ' ******************* inicializando variaveis temporarias *************
    CmbContas.Text = ""
    CmbOperadores.Text = ""
    TxtNumero.Text = ""
    If codigoSelecionado <> "" Then
        ultimaOpcao = 1
    End If
    If operadorSelecionado <> "" Then
        ultimaOpcao = 2
    End If
    If numeralSelecionado <> "" Then
        ultimaOpcao = 3
    End If
    

End Sub

Private Sub CmdSalvar_Click()
    '  Critica de inclusão
    If ultimaOpcao = 2 Then
        MsgBox "Finalização de expressão inválida", vbInformation, "Erro de inclusão"
        CmbContas.Text = ""
        CmbOperadores.Text = ""
        TxtNumero.Text = ""
        Exit Sub
    End If
        
    Conexao.BeginTrans
    TelaPOperacoes.MousePointer = vbHourglass
    Dim EquacaoFinal As String
    Dim cd_item As Integer
    cd_item = chavePai
    EquacaoFinal = TxtEquacaoFinal.Text
    XGT_SQL = "INSERT INTO ItensPDiversos_Formula (itpd_cd_item, itpf_formula_tx)" & _
              "VALUES (" & cd_item & _
              ",'" & EquacaoFinal & "')"
    Conexao.Execute XGT_SQL
    Conexao.CommitTrans
    TelaPOperacoes.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdLimpar_Click()
    CmbContas.Text = ""
    CmbOperadores.Text = ""
    TxtNumero.Text = ""
    TxtEquacaoFinal.Text = ""
    ' *************** inicializa ultima opção inserida *****************
    ultimaOpcao = 0
End Sub

Private Sub Command1_Click()

    TelaPOperacoes.MousePointer = vbDefault
    Unload Me
    
End Sub

Private Sub Form_Load()
    ' *************** inicializa ultima opção inserida *****************
    ultimaOpcao = 0
    ' *************** Carga da combo de operador ***********************
    CmbOperadores.AddItem "+"
    CmbOperadores.ItemData(CmbOperadores.NewIndex) = 1
    CmbOperadores.AddItem "-"
    CmbOperadores.ItemData(CmbOperadores.NewIndex) = 2
    CmbOperadores.AddItem "*"
    CmbOperadores.ItemData(CmbOperadores.NewIndex) = 3
    CmbOperadores.AddItem "/"
    CmbOperadores.ItemData(CmbOperadores.NewIndex) = 4

End Sub

Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    ' tratamento do conteudo do numeral
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 45 Then
        KeyAscii = 13
    End If
End Sub
