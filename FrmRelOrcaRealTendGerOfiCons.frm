VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelOrcaRealTendGerOfiCons 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Orçado X Realizado X Tendência Gerencial/Oficial Consolidado"
   ClientHeight    =   7755
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8595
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
   ScaleHeight     =   7755
   ScaleWidth      =   8595
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox ChkPlanilhas 
      Caption         =   "Plan. Consolidada + Individuais"
      Height          =   495
      Left            =   5400
      TabIndex        =   18
      Top             =   6240
      Width           =   2775
   End
   Begin VB.Frame FraOpcoes 
      Caption         =   "Extração : "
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
      Left            =   5280
      TabIndex        =   17
      Top             =   6000
      Width           =   3015
   End
   Begin VB.OptionButton OptOrigemTot 
      Caption         =   "Ambos"
      Height          =   500
      Left            =   4200
      TabIndex        =   16
      Top             =   6240
      Value           =   -1  'True
      Width           =   885
   End
   Begin VB.OptionButton OptOrigemGer 
      Caption         =   "Gerencial"
      Height          =   500
      Left            =   3120
      TabIndex        =   15
      Top             =   6240
      Width           =   1000
   End
   Begin VB.OptionButton OptOrigemOfi 
      Caption         =   "Oficial"
      Height          =   500
      Left            =   2160
      TabIndex        =   14
      Top             =   6240
      Width           =   1000
   End
   Begin VB.Frame FraOrigem 
      Caption         =   "Origem : "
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
      Left            =   1920
      TabIndex        =   13
      Top             =   6000
      Width           =   3255
   End
   Begin VB.Frame FraPlanosAlternativos 
      Caption         =   "Planos Alternativos : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1700
      Left            =   240
      TabIndex        =   10
      Top             =   4080
      Width           =   8055
      Begin VB.ListBox LsbPAs 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   12
         Top             =   550
         Width           =   7820
      End
      Begin VB.CheckBox ChkSelecionarPlanos 
         Caption         =   "Selecionar todos"
         Height          =   255
         Left            =   160
         TabIndex        =   11
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.Frame FraCentrosResultado 
      Caption         =   "Centros de Resultado / Custo : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1700
      Left            =   240
      TabIndex        =   7
      Top             =   2160
      Width           =   8055
      Begin VB.CheckBox ChkSelecionarCRs 
         Caption         =   "Selecionar todos"
         Height          =   255
         Left            =   160
         TabIndex        =   9
         Top             =   240
         Width           =   2415
      End
      Begin VB.ListBox LsbCRs 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   550
         Width           =   7820
      End
   End
   Begin VB.Frame FraEmpresas 
      Caption         =   "Empresas : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1700
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   8055
      Begin VB.ListBox LsbEmpresas 
         Height          =   960
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   550
         Width           =   7820
      End
      Begin VB.CheckBox ChkSelecionarEmpresas 
         Caption         =   "Selecionar todas"
         Height          =   255
         Left            =   160
         TabIndex        =   5
         Top             =   240
         Width           =   2415
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período : "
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
      Top             =   6000
      Width           =   1575
      Begin MSComCtl2.DTPicker DtpPeriodo 
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Top             =   315
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   124977155
         CurrentDate     =   44197
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   7080
      TabIndex        =   1
      Top             =   7080
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5640
      TabIndex        =   0
      Top             =   7080
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelOrcaRealTendGerOfiCons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub ChkSelecionarCRs_Click()

    Dim XLI_I As Integer
    
    For XLI_I = 0 To LsbCRs.ListCount - 1
        LsbCRs.Selected(XLI_I) = ChkSelecionarCRs.Value
    Next XLI_I

    If ChkSelecionarCRs.Value = 1 Then
        ChkSelecionarCRs.Caption = "Remover seleção"
    Else
        ChkSelecionarCRs.Caption = "Selecionar todos"
    End If


End Sub

Private Sub ChkSelecionarEmpresas_Click()

    Dim XLI_I As Integer
    
    For XLI_I = 0 To LsbEmpresas.ListCount - 1
        LsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I

    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If

End Sub

Private Sub ChkSelecionarPlanos_Click()

    Dim XLI_I As Integer
    
    For XLI_I = 0 To LsbPAs.ListCount - 1
        LsbPAs.Selected(XLI_I) = ChkSelecionarPlanos.Value
    Next XLI_I

    If ChkSelecionarPlanos.Value = 1 Then
        ChkSelecionarPlanos.Caption = "Remover seleção"
    Else
        ChkSelecionarPlanos.Caption = "Selecionar todos"
    End If

End Sub

Private Sub CmdCancelar_Click()

  Unload Me
  
End Sub

Private Sub dtpPeriodo_LostFocus()

    DtpPeriodo.Value = CDate("01/" + CStr(Month(DtpPeriodo.Value)) + "/" + CStr(Year(DtpPeriodo.Value)))
    
End Sub

Private Sub Form_Load()

    '
    ' - Monta o ListBox para seleção de Empresas
    ' -------------------------------------------------------------------------
    CarregaListaEmpresas
    ChkSelecionarEmpresas.Value = 0
    
    '
    ' - Monta o ListBox para seleção de Centros de Resultado/Custo
    ' -------------------------------------------------------------------------
    CarregaListaCRs
    ChkSelecionarCRs.Value = 0
    
    '
    ' - Monta o ListBox para seleção dos Planos Alternativos
    ' -------------------------------------------------------------------------
    CarregaListaPAs
    ChkSelecionarPlanos.Value = 0
    
    '
    ' - Inicializa demais controles
    ' -------------------------------------------------------------------------
    DtpPeriodo.Value = "01/" & Format(Date, "YYYY")
    
    OptOrigemOfi.Value = False
    OptOrigemGer.Value = False
    OptOrigemTot.Value = True
    
    ChkPlanilhas.Value = 0
        
End Sub

Private Sub CmdImprimir_Click()
  
    Dim XLT_SQL()               As String               ' - Array dinâmico de SQLs a executar
    Dim XLI_EMP                 As Integer              ' - Qtde. de itens em Lsbempresas
    Dim XLT_EMP                 As String               ' - Códigos de Empresa separados por ";"
    Dim XLO_EMP()               As String               ' - Array dinâmico de códigos de Empresa
    Dim XLI_CRS                 As Integer              ' - Qtde. de itens em LsbCRs
    Dim XLT_CRS                 As String               ' - Códigos de Centro de Resultado/Custo separados por ";"
    Dim XLO_CRS()               As String               ' - Array dinãmico de códigos de Centro de Resultado/Custo
    Dim XLI_PAS                 As Integer              ' - Qtde. de itens em LsbPAs
    Dim XLT_PAS                 As String               ' - Códigos de Planos Alternativos separados por ";"
    Dim XLO_PAS()               As String               ' - Array dinãmico de códigos de Planos Alternativos
    Dim XLT_FILTRO_EMP()        As String
    Dim XLT_FILTRO_CRS()        As String
    Dim XLT_FILTRO_PAS()        As String
    Dim XLT_FILTRO_PER()        As String
    Dim XLT_SHEET_TITLE()       As String
    Dim XLT_SHEET_LABEL()       As String
    Dim XLI_ECP                 As Integer
    Dim XLI_I                   As Integer
    Dim XLI_J                   As Integer
    Dim XLI_K                   As Integer
    Dim XLI_L                   As Integer
    Dim XLT_AOG                 As String * 1
        
    '
    ' - Extrai a lista de Empresas e retira os espaços dos códigos editados
    ' -------------------------------------------------------------------------
    XLT_EMP = funGetSelectedItems(LsbEmpresas, ";")
    
    '
    ' - Extrai a lista de CR's e retira os pontos dos códigos editados
    ' -------------------------------------------------------------------------
    XLT_CRS = funGetSelectedItems(LsbCRs, ";")
    
    '
    ' - Extrai a lista de Planos Alternativos
    ' -------------------------------------------------------------------------
    XLT_PAS = funGetSelectedItems(LsbPAs, ";")
    
    If XLT_EMP = "" Then
        MsgBox "Selecione pelo menos uma Empresa.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
        
    If XLT_CRS = "" Then
        MsgBox "Selecione pelo menos um Centro de Resultado/Custo.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    If XLT_PAS = "" Then
        MsgBox "Selecione pelo menos um Plano Alternativo.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    '
    ' - Estabelece a quantidade de combinações para definir o tamanho dos Arrays
    ' -------------------------------------------------------------------------
    XLI_EMP = funCountSelectedItems(LsbEmpresas)
    XLI_CRS = funCountSelectedItems(LsbCRs)
    XLI_PAS = funCountSelectedItems(LsbPAs)
    XLI_ECP = (XLI_EMP * XLI_CRS * XLI_PAS)
    
    '
    ' - Avisa ao usuário/operador com relação à quantidade de combinações e
    '   possíveis consequências
    ' -------------------------------------------------------------------------
    XLI_J = 0
    
    If XLI_ECP > 1 Then
    
        If ChkPlanilhas.Value = 1 Then
        
            XLI_ECP = XLI_ECP + 1
            
            If XLI_ECP <= 50 Then
                XLI_J = MsgBox("A quantidade de parâmetros selecionados, gera um total de " & Str(XLI_ECP) & " combinações, o que pode consumir muitos recursos do seu equipamento, podendo haver uma demora maior que o esperado." & vbCrLf & "Observação: Caso opte por planilhas individuais, somente o relatório consolidado será apresentado na tela. Os demais estarão disponíveis na extração para o Excel.", vbOKCancel, "AVISO")
            Else
                XLI_J = MsgBox("A quantidade de parâmetros selecionados, gera um total de " & Str(XLI_ECP) & " combinações, o que pode consumir recursos do seu equipamento em demasia, podendo inclusive congelar a aplicação." & vbCrLf & "Observação: Caso opte por planilhas individuais, somente o relatório consolidado será apresentado na tela. Os demais estarão disponíveis na extração para o Excel.", vbOKCancel, "AVISO")
            End If
        
            If XLI_J <> 1 Then
                Exit Sub
            End If
            
        Else
            XLI_ECP = 1
        End If
        
    End If
            
    Me.MousePointer = vbHourglass
    
    '
    ' - Redimenciona os Vetores/Arrays conforme a necessidade
    ' -------------------------------------------------------------------------
    ReDim XLO_EMP(XLI_EMP)
    ReDim XLO_CRS(XLI_CRS)
    ReDim XLO_PAS(XLI_PAS)
    
    ReDim XLT_SQL(0 To XLI_ECP - 1)
    ReDim XLT_FILTRO_EMP(0 To XLI_ECP - 1)
    ReDim XLT_FILTRO_CRS(0 To XLI_ECP - 1)
    ReDim XLT_FILTRO_PAS(0 To XLI_ECP - 1)
    ReDim XLT_FILTRO_PER(0 To XLI_ECP - 1)
    ReDim XLT_SHEET_TITLE(0 To XLI_ECP - 1)
    ReDim XLT_SHEET_LABEL(0 To XLI_ECP - 1)

    '
    ' - Popula os Vetores/Arrays de parâmetros com os códigos para geração das
    '   consultas SQL individuais e consolidada (na última posição)
    ' -------------------------------------------------------------------------
    XLO_EMP = Split(XLT_EMP, ";")
    XLO_CRS = Split(XLT_CRS, ";")
    XLO_PAS = Split(XLT_PAS, ";")
    
    '
    ' - Opção de tipo de contabilidade: Oficial, Gerencial ou Ambas
    ' -------------------------------------------------------------------------
    If OptOrigemTot.Value = True Then
        XLT_AOG = "A"
    Else
        If OptOrigemOfi.Value = True Then
            XLT_AOG = "O"
        Else
            XLT_AOG = "G"
        End If
    End If
    
    '
    ' - Popula o Vetor/Array de RecordSet, conforme a seguinte lei de formação:
    '   Indice = 0 - Planilha consolidadora
    '   Indice > 0 - Planilhas individuais
    ' -------------------------------------------------------------------------
    XLI_L = 0
    
    '
    ' - Monta o SQL para execução da Stored Procedure para a planilha
    '   Consolidadora
    ' -------------------------------------------------------------------------
    XLT_SQL(XLI_L) = "EXEC sp_sel_orcadoXrealizadoXtendenciaGerOfiCons  " & _
                     "@lista_empr = '" & Replace(XLT_EMP, " ", "") & "', " & _
                     "@lista_pldi = '" & Replace(XLT_PAS, " ", "") & "', " & _
                     "@lista_cere = '" & Replace(XLT_CRS, ".", "") & "', " & _
                     "@mesAnoCompetencia = '" & Format(DtpPeriodo.Value, "YYYY-MM-DD") & "', " & _
                     "@opcao = '" & XLT_AOG & "' "
    
    '
    ' - Monta os filtros para o cabeçalho do Grid e das planilhas
    ' -------------------------------------------------------------------------
    If XLI_EMP = 1 Then
        XLT_FILTRO_EMP(XLI_L) = "Empresa: " & LTrim(GetSelectedItem(LsbEmpresas, XLO_EMP(XLI_L)))
    Else
        XLT_FILTRO_EMP(XLI_L) = "Empresas: " & Replace(XLT_EMP, ";", ", ")
    End If
    
    If XLI_CRS = 1 Then
        XLT_FILTRO_CRS(XLI_L) = "Centro de Custo: " & LTrim(GetSelectedItem(LsbCRs, XLO_CRS(XLI_L)))
    Else
        XLT_FILTRO_CRS(XLI_L) = "Centros de Custo: " & Replace(XLT_CRS, ";", ", ")
    End If
    
    If XLI_PAS = 1 Then
        XLT_FILTRO_PAS(XLI_L) = "Plano Alternativo: " & LTrim(GetSelectedItem(LsbPAs, XLO_PAS(XLI_L)))
    Else
        XLT_FILTRO_PAS(XLI_L) = "Planos Alternativos: " & Replace(XLT_PAS, ";", ", ")
    End If
    
    XLT_FILTRO_PER(XLI_L) = "Período: " & Format(DtpPeriodo.Value, "MM/YYYY")
    XLT_SHEET_TITLE(XLI_L) = "Relatório de Orçamento e Tendência "
    
    If XLT_AOG = "G" Then
        XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Gerencial "
    Else
        If XLT_AOG = "O" Then
            XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Oficial "
        Else
            XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Gerencial/Oficial "
        End If
    End If
    
    If XLI_EMP > 1 Or XLI_PAS > 1 Or XLI_CRS > 1 Then
        XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Consolidado"
    End If
    
    '
    ' - Define o nome da planilha a extrair
    ' -------------------------------------------------------------------------
    If XLI_EMP > 1 Or XLI_PAS > 1 Or XLI_CRS > 1 Then
        XLT_SHEET_LABEL(XLI_L) = "Consolidado"
    Else
         XLT_SHEET_LABEL(XLI_L) = "Emp-" & XLO_EMP(XLI_I) & "_CC-" & XLO_CRS(XLI_K) & "_PA-" & XLO_PAS(XLI_J)
    End If
    
    '
    ' - Combina os parâmetros selecionados, para montar os SQLs e demais
    '   parâmetros para a tela de geração do Grid e exportação para o Excel
    ' -------------------------------------------------------------------------
    If (ChkPlanilhas.Value = 1 And XLI_ECP > 1) Then
    
        For XLI_I = 0 To XLI_EMP - 1
        
            For XLI_J = 0 To XLI_PAS - 1
            
                For XLI_K = 0 To XLI_CRS - 1
                
                    XLI_L = XLI_L + 1
                    
                    '
                    ' - Monta o SQL para execução da Stored Procedure para as planilhas
                    '   individuais
                    ' ---------------------------------------------------------------------
                    XLT_SQL(XLI_L) = "EXEC sp_sel_orcadoXrealizadoXtendenciaGerOfiCons  " & _
                                     "@lista_empr = '" & Replace(XLO_EMP(XLI_I), " ", "") & "', " & _
                                     "@lista_pldi = '" & Replace(XLO_PAS(XLI_J), " ", "") & "', " & _
                                     "@lista_cere = '" & Replace(XLO_CRS(XLI_K), ".", "") & "', " & _
                                     "@mesAnoCompetencia = '" & Format(DtpPeriodo.Value, "YYYY-MM-DD") & "', " & _
                                     "@opcao = '" & XLT_AOG & "' "
                    
                    XLT_FILTRO_EMP(XLI_L) = "Empresa: " & GetSelectedItem(LsbEmpresas, XLO_EMP(XLI_I))
                    XLT_FILTRO_CRS(XLI_L) = "Centro de Custo: " & GetSelectedItem(LsbCRs, XLO_CRS(XLI_K))
                    XLT_FILTRO_PAS(XLI_L) = "Plano Alternativo: " & GetSelectedItem(LsbPAs, XLO_PAS(XLI_J))
                    XLT_FILTRO_PER(XLI_L) = "Período: " & Format(DtpPeriodo.Value, "MM/YYYY")
                    XLT_SHEET_TITLE(XLI_L) = "Relatório de Orçamento e Tendência "
                    
                    If XLT_AOG = "G" Then
                        XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Gerencial"
                    Else
                        If XLT_AOG = "O" Then
                            XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Oficial"
                        Else
                            XLT_SHEET_TITLE(XLI_L) = XLT_SHEET_TITLE(XLI_L) & "Gerencial/Oficial"
                        End If
                    End If
                    
                    XLT_SHEET_LABEL(XLI_L) = "Emp-" & XLO_EMP(XLI_I) & "_CC-" & XLO_CRS(XLI_K) & "_PA-" & XLO_PAS(XLI_J)
                                                                   
                Next
            
            Next
        
        Next

    End If
    
    '
    ' - Chama/instancia TelaGridToExcelMultiSheet passando os arrays de recordset
    '   e demais objetos
    ' -------------------------------------------------------------------------
    TelaGridToExcelMultiSheet.BuildGrid XLT_SQL, XLT_FILTRO_EMP, XLT_FILTRO_CRS, XLT_FILTRO_PAS, XLT_FILTRO_PER, XLT_SHEET_TITLE, XLT_SHEET_LABEL
            
    Me.MousePointer = vbDefault
    
End Sub

'
' - Carrega o ListBox LsbEmpresas com as informações de Empresas associadas ao usuário/operador
' ----------------------------------------------------------------------------------------------
Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA             As ADODB.Recordset
    Dim XLT_SQL                 As String
    Dim XLI_INDICEEMPRESAATUAL  As Integer
    Dim XLI_I                   As Integer
    Dim XLT_J                   As String

    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY Empresas.empr_cd_Empresa "

    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico

    If Not XLO_EMPRESA.EOF Then
    
        XLI_INDICEEMPRESAATUAL = 0
        
        '
        ' - Move para o primeiro registro do Recordset
        ' -------------------------------------------------
        XLO_EMPRESA.MoveFirst
        
        While Not XLO_EMPRESA.EOF
        
            XLT_J = Format(XLO_EMPRESA.Fields("empr_cd_Empresa").Value, "@@@@")
            
            '
            ' - Adiciona a empresa à lista
            ' ---------------------------------------------
            LsbEmpresas.AddItem (XLT_J & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")
            
            '
            ' - Guarda o indice da empresa atual que foi
            '   adicionada na lista
            ' ---------------------------------------------
            If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
            XLI_INDICEEMPRESAATUAL = XLI_I
            End If
            
            XLI_I = XLI_I + 1
                       
            '
            ' - Move para o próximo registro do Recordset
            ' ---------------------------------------------
            XLO_EMPRESA.MoveNext
            
        Wend
        
        '
        ' - Seleciona a empresa atual na lista
        ' -------------------------------------------------
        LsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True
        
    End If

    XLO_EMPRESA.Close
    Set XLO_EMPRESA = Nothing

End Sub

'
' - Carrega o ListBox LsbCRs com as informações de Centros de Resultado/Custo
' ----------------------------------------------------------------------------------------------
Private Sub CarregaListaCRs()

    Dim XLO_CRS                 As ADODB.Recordset
    Dim XLT_SQL                 As String

    XLT_SQL = "SELECT *" & _
              " FROM  ConsGENCRcombo" & _
              " WHERE empr_cd_empresa = " & PCodEmpresa & _
              "   AND cere_tx_status = 'A'" & _
              "   AND cere_tx_Tipo = 'A'" & _
              " ORDER BY cere_cd_estruturado"

    SubQOpenRecordset XLO_CRS, XLT_SQL, Estatico

    If Not XLO_CRS.EOF Then
    
        '
        ' - Move para o primeiro registro do Recordset
        ' -------------------------------------------------
        XLO_CRS.MoveFirst
       
        While Not XLO_CRS.EOF

            '
            ' - Adiciona o CR à lista
            ' -----------------------------------------------
            LsbCRs.AddItem (XLO_CRS.Fields("cere_cd_estruturado").Value & " - " & XLO_CRS.Fields("cere_tx_descricao").Value)
                        
            '
            ' - Move para o próximo registro do Recordset
            ' ---------------------------------------------
            XLO_CRS.MoveNext

        Wend

    End If

  XLO_CRS.Close
  
  Set XLO_CRS = Nothing

End Sub

'
' - Carrega o ListBox LsbCRs com as informações de Centros de Resultado/Custo
' ----------------------------------------------------------------------------------------------
Private Sub CarregaListaPAs()

    Dim XLO_PAS                 As ADODB.Recordset
    Dim XLT_SQL                 As String

    XLT_SQL = "SELECT * " & _
              "FROM PlanosDiversos " & _
              "WHERE empr_cd_empresa = " & PCodEmpresa & _
              " ORDER BY pldi_tx_descricao"

    SubQOpenRecordset XLO_PAS, XLT_SQL, Estatico

    If Not XLO_PAS.EOF Then
        
        '
        ' - Move para o primeiro registro do Recordset
        ' -------------------------------------------------
        XLO_PAS.MoveFirst
       
        While Not XLO_PAS.EOF
            
            '
            ' - Adiciona o CR à lista
            ' -----------------------------------------------
            LsbPAs.AddItem (XLO_PAS.Fields("pldi_cd_codigo").Value & " - " & XLO_PAS.Fields("pldi_tx_descricao").Value)
            
            '
            ' - Move para o próximo registro do Recordset
            ' ---------------------------------------------
            XLO_PAS.MoveNext

        Wend

    End If

  XLO_PAS.Close
  
  Set XLO_PAS = Nothing

End Sub

Private Function ListBoxToString(XLO_LIST As ListBox) As String

    Dim XLT_ITENS As String
    Dim XLI_I     As Integer
    Dim XLT_SEP   As String
        
    XLT_ITENS = ""
    XLT_SEP = "," & vbCrLf
    
    For XLI_I = 0 To XLO_LIST.ListCount - 1
    
        If XLO_LIST.Selected(XLI_I) Then
            XLT_ITENS = XLT_ITENS & XLO_LIST.List(XLI_I) & XLT_SEP
        End If
    
    Next

    If XLT_ITENS <> "" Then
         XLT_ITENS = Mid(XLT_ITENS, 1, Len(XLT_ITENS) - Len(XLT_SEP))
    End If

    ListBoxToString = XLT_ITENS

End Function

Private Function GetSelectedItem(XLO_LIST As ListBox, XLT_PATTERN As String) As String

    Dim XLT_ITEM As String
    Dim XLI_I     As Integer
    
    XLT_ITEM = ""
    
    For XLI_I = 0 To XLO_LIST.ListCount - 1
    
        If XLO_LIST.Selected(XLI_I) Then
        
            If RTrim(LTrim(Split(XLO_LIST.List(XLI_I), "-")(0))) = XLT_PATTERN Then
            
                XLT_ITEM = XLO_LIST.List(XLI_I)
                
                Exit For
              
            End If
                    
        End If
    
    Next

    GetSelectedItem = XLT_ITEM

End Function

