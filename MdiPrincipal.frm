VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "QUALIORC"
   ClientHeight    =   4155
   ClientLeft      =   870
   ClientTop       =   3180
   ClientWidth     =   10515
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   16
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "PlanoAlternativo"
            Object.ToolTipText     =   "Planos Alternativos"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Orcamentos"
            Object.ToolTipText     =   "Orçamentos"
            Object.Tag             =   ""
            ImageIndex      =   2
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Cotacao"
            Object.ToolTipText     =   "Cotações"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "DemOrc"
            Object.ToolTipText     =   "Demonstrativo de Orçamento"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "CustoPC"
            Object.ToolTipText     =   "Custos - Plano Contábil"
            Object.Tag             =   ""
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "CustoPA"
            Object.ToolTipText     =   "Custos - Plano Alternativo"
            Object.Tag             =   ""
            ImageIndex      =   6
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "OrcXreal"
            Object.ToolTipText     =   "Orçado X Realizado"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressora"
            Object.ToolTipText     =   "Impressoras"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
         BeginProperty Button13 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Calculadora"
            Object.ToolTipText     =   "Calculadora"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button15 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button16 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.Tag             =   "Sair"
            ImageIndex      =   12
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   7800
         Picture         =   "MdiPrincipal.frx":08CA
         ScaleHeight     =   375
         ScaleWidth      =   1650
         TabIndex        =   5
         Top             =   15
         Width           =   1650
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   9600
         TabIndex        =   4
         Top             =   0
         Width           =   750
         _Version        =   65536
         _ExtentX        =   1323
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "   R 1.28"
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
      Begin VB.PictureBox p_hlp_indice 
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   5775
         ScaleHeight     =   330
         ScaleWidth      =   390
         TabIndex        =   3
         Top             =   15
         Width           =   390
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   3825
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   10585
            MinWidth        =   10585
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3069
            MinWidth        =   3069
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   2822
            MinWidth        =   2822
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   4125
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   150
      Top             =   1950
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   150
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   165
      Top             =   1290
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   12
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1121
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":143B
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1755
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1A6F
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1D89
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":20A3
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":23BD
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":26D7
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":29F1
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2D0B
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2E1D
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2F2F
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuCr 
         Caption         =   "C&entros de Custos"
      End
      Begin VB.Menu MnuContas 
         Caption         =   "Plano de C&ontas"
      End
      Begin VB.Menu MnuPAlternativo 
         Caption         =   "Planos &Alternativos"
      End
      Begin VB.Menu Sep1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuIndexadores 
         Caption         =   "I&ndexadores"
      End
   End
   Begin VB.Menu MnuMovimentacoes 
      Caption         =   "Mo&vimentações"
      Begin VB.Menu MnuOrcamento 
         Caption         =   "&Orçamentos"
      End
      Begin VB.Menu MnuCotacoes 
         Caption         =   "Co&tações"
      End
      Begin VB.Menu MnuSaldos 
         Caption         =   "&Saldo Plano Alternativo"
      End
   End
   Begin VB.Menu MnuRel 
      Caption         =   "Consultas/&Relatórios"
      Begin VB.Menu MnuRelOrcamentos 
         Caption         =   "&Orçamento"
      End
      Begin VB.Menu MnuRelOrcamentosFCaixa 
         Caption         =   "Orçamento - &Fluxo de Caixa"
      End
      Begin VB.Menu MnuRelOrcamentosResultado 
         Caption         =   "Orçamento - Re&sultado"
      End
      Begin VB.Menu MnuEspaco1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuPlanoContabil 
         Caption         =   "Demonstrativo de &Custo"
      End
      Begin VB.Menu MnuCustoRateio 
         Caption         =   "&Demonstrativo de Custo com Rateio"
      End
      Begin VB.Menu MnuEspaco2 
         Caption         =   "-"
      End
      Begin VB.Menu MnuOrcReal 
         Caption         =   "Orçado X &Realizado"
      End
      Begin VB.Menu MnuOrcRealCR 
         Caption         =   "Orçado X &Realizado por CR"
      End
      Begin VB.Menu MnuRealizadoPlanoAlternativo 
         Caption         =   "&Orçado X Realizado (Plano Alternativo)"
      End
      Begin VB.Menu MnuOrcadoRealizadoTendencia 
         Caption         =   "Orçado X Realizado X Tendência"
      End
      Begin VB.Menu MnuOrcadoRealizadoTendenciaConsolidado 
         Caption         =   "Orçado X Realizado X Tendência Consolidado"
      End
      Begin VB.Menu MnuOrcadoRealizadoTendenciaGerencialOficialConsolidado 
         Caption         =   "Orçado X Realizado X Tendência Gerencial/Oficial Consolidado"
      End
      Begin VB.Menu MnuRelPlanosAlternativos 
         Caption         =   "&Planos Alternativos"
      End
      Begin VB.Menu MnuEspaco3 
         Caption         =   "-"
      End
      Begin VB.Menu mniAcompanhamentoLucratividade 
         Caption         =   "Acompanhamento de Lucratividade"
      End
      Begin VB.Menu mniSep999 
         Caption         =   "-"
      End
      Begin VB.Menu MnuRelItensInvestimento 
         Caption         =   "Itens de Investimento"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiOrc"
      End
      Begin VB.Menu sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuAtiva 
         Caption         =   "&Alterar Empresa Ativa"
      End
      Begin VB.Menu MnuControleSenhas 
         Caption         =   "&Senhas"
      End
      Begin VB.Menu Sep2 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConBanco 
         Caption         =   "Configurar &Banco de Dados"
      End
      Begin VB.Menu MnuControleImpressora 
         Caption         =   "&Configurar Impressora"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit

Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
    BarraFerramentasPressionada = True
    
    Select Case Button.Key
    
    Case "PlanoAlternativo"
        If Not FunVerifica_Permissao("TelaPAlternativo", "1") Then Exit Sub
                
        MdiPrincipal.MousePointer = vbHourglass
        TelaPAlternativos.Show
        
        If FunLocalizaJanelasAtivas("TelaPAlternativos") <> -1 Then
            TelaPAlternativos.SetFocus
        End If
        
        MdiPrincipal.MousePointer = vbDefault
    
    Case "Orcamentos"
        If Not FunVerifica_Permissao("TelaOrcamento", "1") Then Exit Sub
        
        MdiPrincipal.MousePointer = vbHourglass
        TelaOrcamento.Show
        
        If FunLocalizaJanelasAtivas("TelaOrcamento") <> -1 Then
            TelaOrcamento.SetFocus
        End If
        
        MdiPrincipal.MousePointer = vbDefault
    
    Case "Cotacao"
        If Not FunVerifica_Permissao("TelaCotacoes", "1") Then Exit Sub
                
        MdiPrincipal.MousePointer = vbHourglass
        XFormulario = "MdiPrincipal"
        TelaCotacoes.Show 1
        MdiPrincipal.MousePointer = vbDefault
    
    Case "DemOrc"
        If Not FunVerifica_Permissao("RelDemOrcamento", "1") Then Exit Sub
        
        XFormulario = "RelDemOrcamento"
        
        If FunLocalizaJanelasAtivas("FrmRelOrcamento") <> -1 Then Unload FrmRelOrcamento
        FrmRelOrcamento.Show
    
    Case "CustoPC"
        If Not FunVerifica_Permissao("FrmRelCustos", "7") Then Exit Sub
        
        If FunLocalizaJanelasAtivas("FrmRelCustos") <> -1 Then Unload FrmRelCustos
        FrmRelCustos.Show
    
    Case "CustoPA"
        If Not FunVerifica_Permissao("FrmRelPAAssociacao", "1") Then Exit Sub
        
        FrmRelPAAssociacao.Show
        
        If FunLocalizaJanelasAtivas("TelaPAlternativos") <> -1 Then
           FrmRelPAAssociacao.SetFocus
        End If
    
    Case "OrcXreal"
        If Not FunVerifica_Permissao("FrmRelOrcadoRealizado", "1") Then Exit Sub
        FrmRelOrcadoRealizado.Show
    
    Case "Impressora"
        CdbImpressora.Action = 5
    
    Case "Calculadora"
        ShellExecute Me.hwnd, "open", "calc.exe", "", "", 1
    
    Case "Sobre"
        frmSobre.Show 1
    
    Case "Sair"
        Unload Me
    
    End Select
    
    BarraFerramentasPressionada = False
    MdiPrincipal.MousePointer = vbDefault
    
End Sub

Private Sub MDIForm_Activate()
    
    ' Carrega formulario para entrada da senha do usuário
    If func_cd_operador = 0 Then
       func_cd_operador = 9999
       FrmSenha.Show 1
    End If

End Sub

Private Sub mniAcompanhamentoLucratividade_Click()
FrmRelAcomp.Show
End Sub

Private Sub MnuAtiva_Click()
    FrmMultiEmpresa.Show 1
End Sub

Private Sub MDIForm_Load()
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
    
    ReDim VetorJanelas(0) As Variant
    
    'TestaProtecao
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
    
    If UCase(PCliente) = "OPEMACS" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
    Else
        subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
    End If
    
    XGT_NomeAplic = "QUALIORC"
    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\QualiOrc")))
    
    If FunVerificaVersao = False Then
        Dim res As VbMsgBoxResult
        
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiOrc nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiOrc """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualiazada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
    End If
    
    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.Path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.Path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If
    
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
    
    'Apresenta a versão do sistema (Executável)
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")
End Sub
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Finaliza = False
    FrmFinalizar.Show 1
    Cancel = Finaliza
End Sub

Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\QualiOrc"))) & "\Atualizador\Atualizador.exe QualiOrc """, vbNormalFocus)
    End
End Sub

Private Sub MnuConBanco_Click()
  FrmConfBanco.Show 1
End Sub

Private Sub MnuContas_Click()
    If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPlanoContas.Show
    If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
        TelaPlanoContas.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuControleImpressora_Click()
    ' Inicia caixa de diálogo de configuração de Impressora
    CdbImpressora.Action = 5
End Sub

Private Sub MnuControleSenhas_Click()
    
    If Not FunVerifica_Permissao("TelaOperador", "4") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaOperador.Show 1
    MdiPrincipal.MousePointer = vbDefault

End Sub

Private Sub MnuCotacoes_Click()
    If Not FunVerifica_Permissao("TelaCotacoes", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "MdiPrincipal"
    TelaCotacoes.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuCr_Click()
    If Not FunVerifica_Permissao("TelaPcr", "1") Then
        Exit Sub
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    TelaPCR.Show
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuFinalizar_Click()
    Unload Me
End Sub

Private Sub MnuIndexadores_Click()
    If Not FunVerifica_Permissao("TelaMoedas", "1") Then
        Exit Sub
    End If
    
    TelaMoedas.Show
    If FunLocalizaJanelasAtivas("TelaMoedas") <> -1 Then
        TelaMoedas.SetFocus
    End If
End Sub

Private Sub MnuOrcadoRealizadoTendencia_Click()
    ' - Inclusão da rotina de segurança em 15/11/2021 - Paulo S. Garcia
    If Not FunVerifica_Permissao("FrmRelOrcadoRealizadoTendencia", "1") Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    FrmRelOrcadoRealizadoTendencia.Show
    If FunLocalizaJanelasAtivas("FrmRelOrcadoRealizadoTendencia") <> -1 Then
        FrmRelOrcadoRealizadoTendencia.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuOrcadoRealizadoTendenciaConsolidado_Click()
    ' - Inclusão da rotina de segurança em 06/12/2021 - Paulo S. Garcia
    If Not FunVerifica_Permissao("FrmRelOrcadoRealizadoTendenciaCons", "1") Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    FrmRelOrcadoRealizadoTendenciaCons.Show
    If FunLocalizaJanelasAtivas("FrmRelOrcadoRealizadoTendenciaCons") <> -1 Then
        FrmRelOrcadoRealizadoTendenciaCons.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuOrcadoRealizadoTendenciaGerencialOficialConsolidado_Click()
    ' - Inclusão da rotina de segurança em 06/12/2021 - Paulo S. Garcia
    If Not FunVerifica_Permissao("FrmRelOrcaRealTendGerOfiCons", "1") Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    FrmRelOrcaRealTendGerOfiCons.Show
    If FunLocalizaJanelasAtivas("FrmRelOrcaRealTendGerOfiCons") <> -1 Then
        FrmRelOrcaRealTendGerOfiCons.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuOrcamento_Click()
'Inclusão da rotina de segurança em 19/08/08 - Patrícia
    MdiPrincipal.MousePointer = vbHourglass
    TelaOrcamento.Show
    If FunLocalizaJanelasAtivas("TelaOrcamento") <> -1 Then
        TelaOrcamento.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuOrcReal_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  FrmRelOrcadoRealizado.Show
End Sub

Private Sub MnuOrcRealCR_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  If Not FunVerifica_Permissao("FrmRelOrcadoRealizadoporCR", "1") Then Exit Sub
  FrmRelOrcadoRealizadoporCR.Show
End Sub

Private Sub MnuPadEmpresa_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        FrmPadraoEmpresa.Show
    Else
        TelaEmpresas.Show
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuPAlternativo_Click()
    If Not FunVerifica_Permissao("TelaPAlternativo", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaPAlternativos.Show
    If FunLocalizaJanelasAtivas("TelaPAlternativos") <> -1 Then
        TelaPAlternativos.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuPlanoContabil_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  If FunLocalizaJanelasAtivas("FrmRelCustos") <> -1 Then Unload FrmRelCustos
  FrmRelCustos.Show
End Sub

Private Sub MnuCustoRateio_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  If Not FunVerifica_Permissao("FrmRelCustosRateio", "1") Then Exit Sub
  If FunLocalizaJanelasAtivas("FrmRelCustosRateio") <> -1 Then Unload FrmRelCustosRateio
  FrmRelCustosRateio.Show
End Sub

Private Sub MnuRealizadoPlanoAlternativo_Click()
  If Not FunVerifica_Permissao("FrmRelRealizadoPAlternativo", "1") Then Exit Sub
  FrmRelRealizadoPlanoAlternativo.Show
  If FunLocalizaJanelasAtivas("FrmRelRealizadoPlanoAlternativo") <> -1 Then
     FrmRelRealizadoPlanoAlternativo.SetFocus
  End If
End Sub

Private Sub MnuRelItensInvestimento_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  If Not FunVerifica_Permissao("FrmRelItensInvestimento", "1") Then Exit Sub
  XFormulario = "FrmRelItensInvestimento"
  If FunLocalizaJanelasAtivas("FrmRelItensInvestimento") <> -1 Then Unload FrmRelItensInvestimento
  FrmRelItensInvestimento.Show
End Sub

Private Sub MnuRelOrcamentos_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  XFormulario = "RelDemOrcamento"
  If FunLocalizaJanelasAtivas("FrmRelOrcamento") <> -1 Then Unload FrmRelOrcamento
  FrmRelOrcamento.Show
End Sub

Private Sub MnuRelOrcamentosFCaixa_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  XFormulario = "RelDemOrcamentoFluxoCaixa"
  If FunLocalizaJanelasAtivas("FrmRelOrcamentoFluxoCaixa") <> -1 Then Unload FrmRelOrcamentoFluxoCaixa
  FrmRelOrcamentoFluxoCaixa.Show
End Sub

Private Sub MnuRelOrcamentosResultado_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  XFormulario = "RelDemOrcamentoResultador"
  If FunLocalizaJanelasAtivas("FrmRelOrcamentoResultado") <> -1 Then Unload FrmRelOrcamentoResultado
  FrmRelOrcamentoResultado.Show
End Sub

Private Sub MnuRelPlanosAlternativos_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  If Not FunVerifica_Permissao("FrmRelPAAssociacao", "1") Then Exit Sub
  FrmRelPAAssociacao.Show
  If FunLocalizaJanelasAtivas("TelaPAlternativos") <> -1 Then
     FrmRelPAAssociacao.SetFocus
  End If
  
End Sub

Private Sub MnuSaldos_Click()
    
    If Not FunVerifica_Permissao("TelaPDiversosSaldo", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaPDiversosSaldo.Show
    If FunLocalizaJanelasAtivas("TelaPDiversosSaldo") <> -1 Then
        TelaPDiversosSaldo.SetFocus
    End If
    MdiPrincipal.MousePointer = vbDefault
    
    
End Sub
