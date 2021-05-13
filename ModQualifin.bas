Attribute VB_Name = "ModQualiFin"
Option Explicit

'Variável que guarda o texto já mascarado
'Global TextoMascara As String
''Variável que Guarda o tipo de Pessoa: F:Fisica,J:Juridica,3:Jurídica Produtos,4:Jurídica Produtos e Serviços
'Global Pessoa As String * 1
''Variável que guarda a classe C:Cliente ou F:Fornecedor
'Global FornClie As String
'Guarda o ultimo valor da duplicata: 1 entrada pode ter até 3 duplicatas
'Global Duplic As String
'Global Chave As Variant 'Declarada no módulo de Variáveis Globais
'Global ChaveF As Variant  'Controla o código da fatura
Global ChaveD As Variant 'controla o código do desconto
Global ChaveDp As Variant 'controla o código da duplicata
Global ChaveGlosaDev As Variant 'controla o código da glosa ou devolucao
Global NFatura As Variant 'Nova fatura
'Global ChaveBanco As Variant
'Global xChave As Variant 'Armazena o valor do bookmark
'Global XFormulario As String 'Indica a partir de que formulario a tela foi chamada
'Global XFormForn As String 'indica qual formulário chamou o formulário de fornecedores
Global XControleTransf As String 'Armazena o nº de controle de um registro

'Variável utilizada na rotina de Prestação de Contas
'Global XPrestContas As String  'Informa se é uma Prestação de Contas ou um Cancelamento.

'Variáveis utilizadas na rotina de TelaDescAcresc
Global XVlDupl As Double 'Armazena o valor do da duplicata utilizado na TelaDuplicatas e TelaDescAcresc

'Variável que guarda a classe E:Entrada ou S:Saída
Global EntSaida As String

'Variável que guarda o tipode Recolhimento 1:ISS ou 2:IRRF
Global TipoRecolhi As String

'Variável que guarda o tipo de pagamento Ch:Cheque, B1:Borderô1 ou B2:Borderô2
Global TipoPagto As String

Function funVerificaStatus(Status As Integer) As String
    If Status = 0 Then 'Previsto
        funVerificaStatus = "P"
    ElseIf Status = 1 Then 'Compromissado
        funVerificaStatus = "C"
    ElseIf Status = 2 Then 'Realizado
        funVerificaStatus = "R"
    End If
End Function

'Global xLocalDescricao As String   'Variavel que definirá o label de Localizar
'Global xLocalCampo As String       'Variável que definirá o campo que será mostrado na lista do combo de Localizar







Function NuloBanco(Texto As Variant) As String
'********* NÃO ESTÁ SENDO UTILIZADA **********
'    If IsNull(Texto) Or Texto = Empty Then
'        NuloBanco = "Null"
'    Else
'        NuloBanco = "'" + Texto + "'"
'    End If
End Function


Function NuloBancoVal(Texto As Variant) As String
'********* NÃO ESTÁ SENDO UTILIZADA **********
'    If IsNull(Texto) Or Texto = Empty Then
'        NuloBancoVal = "Null"
'    Else
'        NuloBancoVal = Str(Texto)
'    End If
End Function



Sub TextoExisteCombo(combo As DBCombo, Texto As String)
    '********* NÃO ESTÁ SENDO UTILIZADA ************
'    If combo.Text <> "" Then
'        If Not combo.MatchedWithList Then
'            MsgBox Texto, vbCritical, "ATENÇÃO"
'            combo.SetFocus
'        End If
'    End If
End Sub
Function TextoExisteGrid(ControleDados As Object, Campo As String, Valor As Variant, TipoValor As String, Mascara As MaskEdBox, TextoErro As String, Campo1 As String, Formato As String) As String
 '******** NÃO ESTÁ SENDO UTILIZADA *********
'    'TextoExisteGrid -> Retorna Campo texto p/ Pnl ou Txt
'    'ControleDados   -> Data que será filtrado
'    'Campo              -> Campo que será filtrado
'    'Valor                 -> Valor que será procurado
'    'TipoValor           -> N:numérico ; T:texto
'    'Mascara            -> MaskEdBox onde será pego o valor
'    'TextoErro          -> Texto apresentado caso não encontrado
'    'Campo1            -> Campo texto p/ Pnl ou Txt
'    'Formato            -> Colocar máscara usando 0 ex.: ## fica "00"
'
'    Dim Selecao As String
'    Dim RecSelecao As Object
'    Dim Ordem As String
'
'    Selecao = UCase(ControleDados.RecordSource)
'    If InStr(Selecao, "ORDER BY") <> 0 Then
'        Ordem = Mid$(Selecao, InStr(Selecao, "ORDER BY"))
'        Selecao = Mid$(Selecao, 1, Len(Selecao) - Len(Ordem))
'    Else
'        Ordem = ""
'    End If
'    If InStr(Selecao, "WHERE") = 0 Then
'        If TipoValor = "N" Then
'            Selecao = Selecao + " WHERE " + Campo + "=" + Str$(Valor)
'        Else
'            Selecao = Selecao + " WHERE " + Campo + "='" + UCase(Valor) + "'"
'        End If
'    Else
'        If TipoValor = "N" Then
'            Selecao = Selecao + " AND " + Campo + "=" + Str$(Valor)
'        Else
'            Selecao = Selecao + " AND " + Campo + "='" + UCase(Valor) + "'"
'        End If
'    End If
'    subQOpenRecordset RecSelecao, Selecao + " " + Ordem, "Estatico"
'    If RecSelecao.EOF And RecSelecao.BOF Then
'        MsgBox TextoErro, vbCritical, "ATENÇÃO"
'        TextoExisteGrid = ""
'        Mascara.Text = "" 'Limpa o campo caso o nº digitado não exista
'        Mascara.SetFocus
'    Else
'        If TipoValor = "N" Then
'            Mascara.Text = Format$(Val(Mascara.Text), Formato)
'        End If
'        TextoExisteGrid = RecSelecao(Campo1)
'    End If
End Function
