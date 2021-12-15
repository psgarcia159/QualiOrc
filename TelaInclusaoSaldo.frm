VERSION 5.00
Begin VB.Form TelaInclusaoSaldo 
   Caption         =   "Inclusão de saldo"
   ClientHeight    =   2085
   ClientLeft      =   60
   ClientTop       =   375
   ClientWidth     =   7560
   LinkTopic       =   "Form1"
   ScaleHeight     =   2085
   ScaleWidth      =   7560
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSair 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Sair"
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
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1200
      Width           =   975
   End
   Begin VB.ComboBox CmbContas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   6015
   End
   Begin VB.TextBox TxtAno 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   6360
      MaxLength       =   4
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin VB.CommandButton CmdIncluir 
      BackColor       =   &H0080FFFF&
      Caption         =   "Incluir"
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
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label LbContas 
      Caption         =   "Centro resultado"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   360
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Ano"
      Height          =   255
      Left            =   6360
      TabIndex        =   3
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "TelaInclusaoSaldo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'subCarregaDadosNV Adodc1, "", "itpd_cd_estruturado", "", "SELECT * FROM ConsORCItensPlanoAlternativo WHERE pldi_cd_codigo = " & Str(TelaPAlternativos.Adodc1.Recordset.Fields("pldi_cd_codigo"))

Dim contaSelecionado As String
Dim codigoSelecionado As String
Dim operadorSelecionado As String
Dim numeralSelecionado As String
Dim codigoPai As String
Dim chavePai As Integer
Dim ultimaOpcao As Integer


Public Sub SubVerificaConta(codigo As Integer)

'    Dim Tb_CentroCustos As ADODB.Recordset
'    Dim programacao As String
'    programacao = ""
'
'    SubQOpenRecordset Tb_CentroCustos, "SELECT * FROM ItensPDiversos_Formula WHERE itpd_cd_item = " & codigo, Estatico
'
'
'    If Tb_CentroCustos.EOF Then
'        TxtEquacaoFinal.Text = ""
'    Else
'        While Not Tb_CentroCustos.EOF
'            TxtEquacaoFinal.Text = Tb_CentroCustos("itpf_formula_tx").Value
'            Tb_CentroCustos.MoveNext
'        Wend
'        ' MsgBox "Esta conta já está programada. Para altera-la, clique no botão Limpar e refaça a fórmula da mesma", vbInformation, "Aviso"
'    End If
End Sub

Private Sub CmdIncluir_Click()
    Dim codigoSelecionado As String
    Dim saldo As Variant
    Dim cd_codigo As String
    saldo = 0#
    codigoSelecionado = CmbContas.Text
    If (codigoSelecionado = "") Then
        MsgBox "Informe um centro de resultado", vbInformation, "Aviso"
        Exit Sub
    End If
    output = Split(codigoSelecionado, " ")
    cd_codigo = output(0)
    Dim anoDigitado As Integer
    anoDigitado = Val(TxtAno.Text)
    If anoDigitado < 1900 Or anoDigitado > 3000 Then
       MsgBox "Informe um ano válido", vbInformation, "Aviso"
       Exit Sub
    End If
    Dim Tb_Saldo As ADODB.Recordset
    Dim sqlString As String
    
    sqlString = "SELECT * FROM SaldoContaAnual WHERE saco_tx_plano_descricao = '" & codigoSelecionado & "' and saco_nr_ano = " & anoDigitado
    
    SubQOpenRecordset Tb_Saldo, sqlString, Estatico


    If Tb_Saldo.EOF Then
        Conexao.BeginTrans
        TelaInclusaoSaldo.MousePointer = vbHourglass
        XGT_SQL = "INSERT INTO SaldoContaAnual (saco_nr_plano, saco_tx_plano_descricao, saco_nr_ano, saco_vl_saldo)" & _
              "VALUES ('" & cd_codigo & "','" & codigoSelecionado & "','" & anoDigitado & "','" & saldo & "')"
        Conexao.Execute XGT_SQL
        Conexao.CommitTrans
        TelaInclusaoSaldo.MousePointer = vbDefault
        Unload Me
    Else
        MsgBox "Registro já existe", vbInformation, "Aviso"
    End If

End Sub

Private Sub CmdSalvar_Click()
    '  Critica de inclusão
'    If ultimaOpcao = 2 Then
'        MsgBox "Finalização de expressão inválida", vbInformation, "Erro de inclusão"
'        CmbContas.Text = ""
'        CmbOperadores.Text = ""
'        TxtNumero.Text = ""
'        Exit Sub
'    End If
'
'    Conexao.BeginTrans
'    Dim EquacaoFinal As String
'    Dim cd_item As Integer
'    cd_item = chavePai
'    EquacaoFinal = TxtEquacaoFinal.Text
'    XGT_SQL = "INSERT INTO ItensPDiversos_Formula (itpd_cd_item, itpf_formula_tx)" & _
'              "VALUES (" & cd_item & _
'              ",'" & EquacaoFinal & "')"
'    Conexao.Execute XGT_SQL
'    Conexao.CommitTrans
'    MdiPrincipal.MousePointer = vbDefault
'    Unload Me
End Sub

Private Sub CmdLimpar_Click()
'    CmbContas.Text = ""
'    CmbOperadores.Text = ""
'    TxtNumero.Text = ""
'    TxtEquacaoFinal.Text = ""
'    ' *************** inicializa ultima opção inserida *****************
'    ultimaOpcao = 0
End Sub

Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim Tb_CentroCustos As ADODB.Recordset
    Dim cd_estruturado As String
    Dim tx_descricao As String
    Dim pldi_cd_alternativo As Integer
    'pldi_cd_alternativo = 13
    ' ************************* Carrega contas sinteticas ************************************
    SubQOpenRecordset Tb_CentroCustos, "SELECT * FROM PlanosDiversos where empr_cd_empresa=" & PCodEmpresa, Estatico
    '    SubQOpenRecordset Tb_CentroCustos, "SELECT * FROM ConsORCItensPlanoAlternativo WHERE pldi_cd_codigo = " & pldi_cd_alternativo & " and itpd_tx_tipo = 'A' order by itpd_cd_estruturado", Estatico
    If Tb_CentroCustos.EOF Then
        MsgBox "Não existem centros de resultados", vbInformation, "Erro de pesquisa"
    Else
        Dim Cont As Integer
        Cont = 0
        While Not Tb_CentroCustos.EOF
            cd_estruturado = Tb_CentroCustos("pldi_cd_codigo").Value
            ' carga na Combo apenas as contas sinteticas anteriores a conta em questão

            tx_descricao = Tb_CentroCustos("pldi_tx_descricao").Value
            Cont = Cont + 1
            CmbContas.AddItem cd_estruturado & " " & tx_descricao
            'CmbContas.AddItem tx_descricao
            CmbContas.ItemData(CmbContas.NewIndex) = Cont

            Tb_CentroCustos.MoveNext
        Wend
    End If

End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    ' tratamento do conteudo do numeral
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 45 Then
        KeyAscii = 13
    End If
End Sub


