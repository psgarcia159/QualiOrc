Attribute VB_Name = "ModQualiORC"
Option Explicit

Type ORCAMENTO
  Ano As Integer
  Mes As Integer
  Revisao As Integer
  PCR As Integer
  Conta As Integer
End Type

Global XGO_ORCAMENTO As ORCAMENTO

Function funDecodificaCampos(XLT_TEXTO As String) As String()
  Dim XLI_POSINI As Integer, XLI_POSFIN As Integer
  Dim VLT_CONTAS() As String
  Dim XLT_CONTA As String
  Dim XLI_TAM As Integer
  
  XLI_POSINI = 1
  XLI_POSFIN = 1
  XLI_TAM = 0
  
  While XLI_POSINI < Len(XLT_TEXTO)
    If Mid(XLT_TEXTO, XLI_POSINI, 1) = "<" Then
      While Mid(XLT_TEXTO, XLI_POSFIN, 1) <> ">"
        XLI_POSFIN = XLI_POSFIN + 1
      Wend
      
      XLT_CONTA = Mid(XLT_TEXTO, XLI_POSINI + 1, XLI_POSFIN - XLI_POSINI - 1)
      ReDim Preserve VLT_CONTAS(XLI_TAM)
      VLT_CONTAS(XLI_TAM) = XLT_CONTA
      XLI_TAM = XLI_TAM + 1
    End If
    XLI_POSFIN = XLI_POSFIN + 1
    XLI_POSINI = XLI_POSFIN
  Wend
  
  funDecodificaCampos = VLT_CONTAS
End Function

Function funPegaValores(VLT_CONTAS() As String) As Double()
  Dim XLI_TAM As Long, XLI_I As Long
  Dim XLT_CONTA As String
  Dim VLI_VALORES() As Double
  Dim XLO_RSVALOR As ADODB.Recordset

  XLI_TAM = UBound(VLT_CONTAS, 1)
  For XLI_I = 0 To XLI_TAM
    XLT_CONTA = VLT_CONTAS(XLI_I)
    SubQOpenRecordset _
      XLO_RSVALOR, _
      "SELECT VlOrcado FROM #Orcamento WHERE CodEstruturado = '" & XLT_CONTA & "'", _
      Dinamico
    ReDim Preserve VLI_VALORES(XLI_I)
    If XLO_RSVALOR.EOF Then
      VLI_VALORES(XLI_I) = 0
    Else
      VLI_VALORES(XLI_I) = XLO_RSVALOR("VlOrcado").Value
    End If
    XLO_RSVALOR.Close
  Next
  
  funPegaValores = VLI_VALORES
End Function

Function funCalculaFormula(XLT_FORMULA As String, VLF_VALORES() As Double) As Double
  Dim XLI_POSINI As Integer, XLI_POSFIN As Integer, XLI_LEN As Integer
  Dim XLI_POSVET As Integer
  Dim XLO_RSCALCULO As ADODB.Recordset
  
  XLI_POSINI = 0
  XLI_POSFIN = 0
  XLI_LEN = Len(XLT_FORMULA)
  XLI_POSVET = 0
  
  'Trata o texto para substituir as contas pelos valores respectivos.
  'Deve seguir a ordem do texto
  While XLI_POSINI < XLI_LEN
    If Mid(XLT_FORMULA, XLI_POSINI + 1, 1) = "<" Then
      While Mid(XLT_FORMULA, XLI_POSFIN + 1, 1) <> ">"
        XLI_POSFIN = XLI_POSFIN + 1
      Wend
      XLT_FORMULA = Left(XLT_FORMULA, XLI_POSINI) & FunTrataFloat(VLF_VALORES(XLI_POSVET)) & Right(XLT_FORMULA, XLI_LEN - XLI_POSFIN - 1)
      XLI_POSINI = 0
      XLI_POSFIN = 0
      XLI_LEN = Len(XLT_FORMULA)
      XLI_POSVET = XLI_POSVET + 1
    Else
      XLI_POSFIN = XLI_POSFIN + 1
      XLI_POSINI = XLI_POSFIN
    End If
  Wend
  
  'Após tratado, executa-o no SQL e retorna o resultado
  SubQOpenRecordset _
    XLO_RSCALCULO, _
    "SELECT " & XLT_FORMULA & " AS Resultado", _
    Estatico
  funCalculaFormula = XLO_RSCALCULO("Resultado").Value
End Function
