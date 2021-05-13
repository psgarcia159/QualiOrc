VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaPlanoContas 
   Caption         =   "Plano de Contas"
   ClientHeight    =   4950
   ClientLeft      =   1800
   ClientTop       =   2370
   ClientWidth     =   11910
   Icon            =   "TelaPlanoContas.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4950
   ScaleWidth      =   11910
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanCopiarContaContabil 
      Height          =   4515
      Left            =   3000
      TabIndex        =   23
      Top             =   0
      Visible         =   0   'False
      Width           =   8415
      _Version        =   65536
      _ExtentX        =   14843
      _ExtentY        =   7964
      _StockProps     =   15
      Caption         =   "Cópia de Conta Contábil"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame fraEmpresa 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   800
         TabIndex        =   29
         Top             =   960
         Width           =   7455
         Begin VB.ListBox lsbEmpresas 
            Height          =   2085
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   555
            Width           =   7200
         End
         Begin VB.CheckBox ChkSelecionarEmpresas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   30
            Top             =   240
            Width           =   2415
         End
      End
      Begin VB.CommandButton CmdConfimarCopia 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Confirmar"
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
         Left            =   6240
         TabIndex        =   25
         Top             =   3975
         Width           =   975
      End
      Begin VB.CommandButton CmdRetornarCopia 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Retornar"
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
         Left            =   7305
         TabIndex        =   24
         Top             =   3975
         Width           =   975
      End
      Begin MSMask.MaskEdBox MskContaCopia 
         Height          =   315
         Left            =   840
         TabIndex        =   26
         Top             =   570
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContasCopia 
         Bindings        =   "TelaPlanoContas.frx":08CA
         Height          =   330
         Left            =   1725
         TabIndex        =   27
         Top             =   570
         Width           =   6540
         _ExtentX        =   11536
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo2"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin MSAdodcLib.Adodc DatContaCopia 
         Height          =   330
         Left            =   2100
         Top             =   4035
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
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
         Caption         =   "DatContaCopia"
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Para:"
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
         Left            =   120
         TabIndex        =   32
         Top             =   1000
         Width           =   540
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Copiar:"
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
         Left            =   120
         TabIndex        =   28
         Top             =   600
         Width           =   660
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8640
      Top             =   3240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSPanel PanSubstituicao 
      Height          =   1845
      Left            =   960
      TabIndex        =   12
      Top             =   1320
      Visible         =   0   'False
      Width           =   8310
      _Version        =   65536
      _ExtentX        =   14658
      _ExtentY        =   3254
      _StockProps     =   15
      Caption         =   " Substituição de ContaContábil"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdCancelar 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Retornar"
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
         Left            =   7185
         TabIndex        =   14
         Top             =   1335
         Width           =   975
      End
      Begin VB.CommandButton CmdConfirmar 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Confirmar"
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
         Left            =   6150
         TabIndex        =   13
         Top             =   1335
         Width           =   975
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   315
         Left            =   1170
         TabIndex        =   17
         Top             =   450
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "TelaPlanoContas.frx":08E6
         Height          =   330
         Left            =   2085
         TabIndex        =   18
         Top             =   450
         Width           =   6090
         _ExtentX        =   10742
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin MSMask.MaskEdBox Mskconta1 
         Height          =   315
         Left            =   1170
         TabIndex        =   19
         Top             =   855
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas1 
         Bindings        =   "TelaPlanoContas.frx":08FD
         Height          =   330
         Left            =   2085
         TabIndex        =   20
         Top             =   855
         Width           =   6090
         _ExtentX        =   10742
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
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
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   1980
         Top             =   1395
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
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
         Caption         =   "DatConta"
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
      Begin MSAdodcLib.Adodc DatConta1 
         Height          =   330
         Left            =   4050
         Top             =   1395
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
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
         Caption         =   "DatConta1"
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
      Begin VB.Label LblContaAntiga 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Substituir:"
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
         Left            =   90
         TabIndex        =   16
         Top             =   495
         Width           =   1020
      End
      Begin VB.Label LblContaNova 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Por:"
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
         Left            =   105
         TabIndex        =   15
         Top             =   885
         Width           =   990
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   420
      Top             =   2220
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaPlanoContas.frx":0915
      Height          =   3690
      Left            =   0
      TabIndex        =   10
      Top             =   120
      Width           =   10200
      _ExtentX        =   17992
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   19
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Estruturado"
      Columns(0).DataField=   "plco_cd_estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "plco_tx_desccontabil"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Código Reduzido"
      Columns(2).DataField=   "plco_cd_codReduzido"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   16
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "S"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue=   "Sintético"
      Columns(3).ValueItems(0).DisplayValue.vt=   8
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "A"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue=   "Analítico"
      Columns(3).ValueItems(1).DisplayValue.vt=   8
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   2
      Columns(3).Caption=   "Tipo"
      Columns(3).DataField=   "plco_tx_tipo"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   16
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "N"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue=   "Nenhuma"
      Columns(4).ValueItems(0).DisplayValue.vt=   8
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "G"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue=   "Genérica"
      Columns(4).ValueItems(1).DisplayValue.vt=   8
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(2)._DefaultItem=   0
      Columns(4).ValueItems(2).Value=   "R"
      Columns(4).ValueItems(2).Value.vt=   8
      Columns(4).ValueItems(2).DisplayValue=   "Receita"
      Columns(4).ValueItems(2).DisplayValue.vt=   8
      Columns(4).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(3)._DefaultItem=   0
      Columns(4).ValueItems(3).Value=   "D"
      Columns(4).ValueItems(3).Value.vt=   8
      Columns(4).ValueItems(3).DisplayValue=   "Despesa"
      Columns(4).ValueItems(3).DisplayValue.vt=   8
      Columns(4).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   4
      Columns(4).Caption=   "Natureza Financeiro"
      Columns(4).DataField=   "plco_tx_recdesp"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Codigo"
      Columns(5).DataField=   "plco_cd_conta"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Natureza Contábil"
      Columns(6).DataField=   "natu_tx_nome"
      Columns(6).DataWidth=   10
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Natureza ECD"
      Columns(7).DataField=   "NaturezaECD"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Orçamento"
      Columns(8).DataField=   "plco_tx_Orcamento"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Classificação"
      Columns(9).DataField=   "plco_tx_classificacao"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Base Caixa"
      Columns(10).DataField=   "plco_bl_BaseCaixa"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Saldo Anterior"
      Columns(11).DataField=   "plco_bl_CompoeSldAnterior"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Código Relacionamento"
      Columns(12).DataField=   "plco_tx_codrelacionamento"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Taxa de Administração"
      Columns(13).DataField=   "Taxa"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Classificação Empr/Obr"
      Columns(14).DataField=   "plco_tx_EmpObr"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Contas Segmentadas"
      Columns(15).DataField=   "ContasSegmentadas"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Conta Contábil Referencial SPED"
      Columns(16).DataField=   "plcr_tx_descricao"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "Conta Contábil Referencial FCONT"
      Columns(17).DataField=   "plcr_tx_descricaofcont"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "SituaçãoValor"
      Columns(18).DataField=   "SituacaoValor"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Status"
      Columns(19).DataField=   "status"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   20
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=20"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2223"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2143"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8720"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=6985"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=6906"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=8720"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(1)._MinWidth=107932928"
      Splits(0)._ColumnProps(16)=   "Column(2).Width=1667"
      Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=1588"
      Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=8720"
      Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=1296"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=1217"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=8720"
      Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(30)=   "Column(3)._MinWidth=6648437"
      Splits(0)._ColumnProps(31)=   "Column(4).Width=1720"
      Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=1640"
      Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=8720"
      Splits(0)._ColumnProps(36)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(37)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(38)=   "Column(5).Width=185"
      Splits(0)._ColumnProps(39)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._WidthInPix=106"
      Splits(0)._ColumnProps(41)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(5).AllowSizing=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._ColStyle=8724"
      Splits(0)._ColumnProps(44)=   "Column(5).Visible=0"
      Splits(0)._ColumnProps(45)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(46)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(48)=   "Column(6).Width=1588"
      Splits(0)._ColumnProps(49)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(6)._WidthInPix=1508"
      Splits(0)._ColumnProps(51)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._ColStyle=8720"
      Splits(0)._ColumnProps(53)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(54)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(55)=   "Column(7).Width=1588"
      Splits(0)._ColumnProps(56)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(57)=   "Column(7)._WidthInPix=1508"
      Splits(0)._ColumnProps(58)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(59)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(60)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(61)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(62)=   "Column(8).Width=1773"
      Splits(0)._ColumnProps(63)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(8)._WidthInPix=1693"
      Splits(0)._ColumnProps(65)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(8)._ColStyle=8721"
      Splits(0)._ColumnProps(67)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(68)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(69)=   "Column(9).Width=2170"
      Splits(0)._ColumnProps(70)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(71)=   "Column(9)._WidthInPix=2090"
      Splits(0)._ColumnProps(72)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(73)=   "Column(9)._ColStyle=529"
      Splits(0)._ColumnProps(74)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(75)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(76)=   "Column(10).Width=1826"
      Splits(0)._ColumnProps(77)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(10)._WidthInPix=1746"
      Splits(0)._ColumnProps(79)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(10)._ColStyle=529"
      Splits(0)._ColumnProps(81)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(83)=   "Column(11).Width=1429"
      Splits(0)._ColumnProps(84)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(11)._WidthInPix=1349"
      Splits(0)._ColumnProps(86)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(11)._ColStyle=529"
      Splits(0)._ColumnProps(88)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(89)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(90)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(91)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(92)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(93)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(94)=   "Column(12)._ColStyle=532"
      Splits(0)._ColumnProps(95)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(96)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(97)=   "Column(13).Width=2275"
      Splits(0)._ColumnProps(98)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(13)._WidthInPix=2196"
      Splits(0)._ColumnProps(100)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(13)._ColStyle=8721"
      Splits(0)._ColumnProps(102)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(103)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(104)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(105)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(106)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(107)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(108)=   "Column(14)._ColStyle=532"
      Splits(0)._ColumnProps(109)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(110)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(111)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(112)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(113)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(114)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(115)=   "Column(15)._ColStyle=532"
      Splits(0)._ColumnProps(116)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(117)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(118)=   "Column(15)._MinWidth=-1"
      Splits(0)._ColumnProps(119)=   "Column(16).Width=5292"
      Splits(0)._ColumnProps(120)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(121)=   "Column(16)._WidthInPix=5212"
      Splits(0)._ColumnProps(122)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(123)=   "Column(16)._ColStyle=532"
      Splits(0)._ColumnProps(124)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(125)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(126)=   "Column(16)._MinWidth=-1"
      Splits(0)._ColumnProps(127)=   "Column(17).Width=5292"
      Splits(0)._ColumnProps(128)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(129)=   "Column(17)._WidthInPix=5212"
      Splits(0)._ColumnProps(130)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(131)=   "Column(17)._ColStyle=532"
      Splits(0)._ColumnProps(132)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(133)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(134)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(135)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(136)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(137)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(138)=   "Column(18)._ColStyle=532"
      Splits(0)._ColumnProps(139)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(140)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(141)=   "Column(19).Width=1773"
      Splits(0)._ColumnProps(142)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(143)=   "Column(19)._WidthInPix=1693"
      Splits(0)._ColumnProps(144)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(145)=   "Column(19)._ColStyle=529"
      Splits(0)._ColumnProps(146)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(147)=   "Column(19).Order=20"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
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
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0,.valignment=2"
      _StyleDefs(37)  =   ":id=28,.locked=-1"
      _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0,.valignment=2"
      _StyleDefs(42)  =   ":id=32,.wraptext=-1,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=54,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=62,.parent=13,.locked=-1"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=14"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=15"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=17"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=70,.parent=13,.alignment=0,.locked=-1"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=110,.parent=13,.alignment=2"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=107,.parent=14"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=108,.parent=15"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=109,.parent=17"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=58,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=56,.parent=15"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=57,.parent=17"
      _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=74,.parent=13,.alignment=2"
      _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=82,.parent=13,.alignment=2"
      _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=14"
      _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=15"
      _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=17"
      _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=86,.parent=13,.alignment=2"
      _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=83,.parent=14"
      _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=84,.parent=15"
      _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=85,.parent=17"
      _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=78,.parent=13"
      _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=75,.parent=14"
      _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=76,.parent=15"
      _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=77,.parent=17"
      _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=66,.parent=13,.alignment=2,.locked=-1"
      _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=64,.parent=15"
      _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=65,.parent=17"
      _StyleDefs(94)  =   "Splits(0).Columns(14).Style:id=90,.parent=13"
      _StyleDefs(95)  =   "Splits(0).Columns(14).HeadingStyle:id=87,.parent=14"
      _StyleDefs(96)  =   "Splits(0).Columns(14).FooterStyle:id=88,.parent=15"
      _StyleDefs(97)  =   "Splits(0).Columns(14).EditorStyle:id=89,.parent=17"
      _StyleDefs(98)  =   "Splits(0).Columns(15).Style:id=94,.parent=13"
      _StyleDefs(99)  =   "Splits(0).Columns(15).HeadingStyle:id=91,.parent=14"
      _StyleDefs(100) =   "Splits(0).Columns(15).FooterStyle:id=92,.parent=15"
      _StyleDefs(101) =   "Splits(0).Columns(15).EditorStyle:id=93,.parent=17"
      _StyleDefs(102) =   "Splits(0).Columns(16).Style:id=98,.parent=13"
      _StyleDefs(103) =   "Splits(0).Columns(16).HeadingStyle:id=95,.parent=14"
      _StyleDefs(104) =   "Splits(0).Columns(16).FooterStyle:id=96,.parent=15"
      _StyleDefs(105) =   "Splits(0).Columns(16).EditorStyle:id=97,.parent=17"
      _StyleDefs(106) =   "Splits(0).Columns(17).Style:id=106,.parent=13"
      _StyleDefs(107) =   "Splits(0).Columns(17).HeadingStyle:id=103,.parent=14"
      _StyleDefs(108) =   "Splits(0).Columns(17).FooterStyle:id=104,.parent=15"
      _StyleDefs(109) =   "Splits(0).Columns(17).EditorStyle:id=105,.parent=17"
      _StyleDefs(110) =   "Splits(0).Columns(18).Style:id=114,.parent=13"
      _StyleDefs(111) =   "Splits(0).Columns(18).HeadingStyle:id=111,.parent=14"
      _StyleDefs(112) =   "Splits(0).Columns(18).FooterStyle:id=112,.parent=15"
      _StyleDefs(113) =   "Splits(0).Columns(18).EditorStyle:id=113,.parent=17"
      _StyleDefs(114) =   "Splits(0).Columns(19).Style:id=102,.parent=13,.alignment=2"
      _StyleDefs(115) =   "Splits(0).Columns(19).HeadingStyle:id=99,.parent=14"
      _StyleDefs(116) =   "Splits(0).Columns(19).FooterStyle:id=100,.parent=15"
      _StyleDefs(117) =   "Splits(0).Columns(19).EditorStyle:id=101,.parent=17"
      _StyleDefs(118) =   "Named:id=33:Normal"
      _StyleDefs(119) =   ":id=33,.parent=0"
      _StyleDefs(120) =   "Named:id=34:Heading"
      _StyleDefs(121) =   ":id=34,.parent=33,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
      _StyleDefs(122) =   ":id=34,.fgcolor=&H80000012&,.wraptext=-1"
      _StyleDefs(123) =   "Named:id=35:Footing"
      _StyleDefs(124) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(125) =   "Named:id=36:Selected"
      _StyleDefs(126) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(127) =   "Named:id=37:Caption"
      _StyleDefs(128) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(129) =   "Named:id=38:HighlightRow"
      _StyleDefs(130) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(131) =   "Named:id=39:EvenRow"
      _StyleDefs(132) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(133) =   "Named:id=40:OddRow"
      _StyleDefs(134) =   ":id=40,.parent=33"
      _StyleDefs(135) =   "Named:id=41:RecordSelector"
      _StyleDefs(136) =   ":id=41,.parent=34"
      _StyleDefs(137) =   "Named:id=42:FilterBar"
      _StyleDefs(138) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaPlanoContas.frx":092A
      Height          =   315
      Left            =   2925
      TabIndex        =   9
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "plco_cd_estruturado"
      BoundColumn     =   "plco_cd_conta"
      Text            =   ""
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   360
      Left            =   0
      TabIndex        =   7
      Top             =   4200
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   635
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdCopiar 
         Caption         =   "&Copiar"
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
         Left            =   8930
         TabIndex        =   33
         Top             =   15
         Width           =   930
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   11050
         Picture         =   "TelaPlanoContas.frx":093F
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   15
         Width           =   375
      End
      Begin VB.CommandButton CmdSubstituicao 
         Caption         =   "Substituir"
         Enabled         =   0   'False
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
         Left            =   7920
         TabIndex        =   21
         Top             =   15
         Width           =   930
      End
      Begin VB.CommandButton CmdOrcamento 
         Caption         =   "&Orcamento"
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
         Left            =   3435
         TabIndex        =   11
         Top             =   15
         Width           =   1125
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
         Left            =   9950
         TabIndex        =   6
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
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
         Left            =   6840
         TabIndex        =   5
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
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
         Left            =   5745
         TabIndex        =   4
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Botao_Fil 
         Caption         =   "Se&leções"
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
         Left            =   4650
         TabIndex        =   3
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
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
         Left            =   2340
         TabIndex        =   2
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdInserir 
         BackColor       =   &H00000000&
         Caption         =   "&Inserir"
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
         Left            =   150
         TabIndex        =   0
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdAlterar 
         BackColor       =   &H00000000&
         Caption         =   "&Alterar"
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
         Left            =   1245
         TabIndex        =   1
         Top             =   15
         Width           =   1020
      End
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Código Estruturado:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   8
      Top             =   3810
      Width           =   2670
   End
End
Attribute VB_Name = "TelaPlanoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Quantid As Long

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
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
        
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

Private Sub HabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        If TDBGrid1.Columns("Tipo") = "A" Then
            CmdOrcamento.Enabled = True
        Else
            CmdOrcamento.Enabled = False
        End If
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdOrcamento.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub

Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdOrcamento.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaPlanoContas
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If

    HabilitaBotoes
        
    TDBGrid1.SetFocus
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
  On Error Resume Next
  If cboLocalizar.BoundText <> "" Then
    Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  On Error Resume Next
  If cboLocalizar.BoundText <> "" Then
    Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub cboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = Mskconta.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub

Private Sub CboPlanoContas1_Change()
    If CboPlanoContas1.Text <> "" Then
        DatConta1.Recordset.Bookmark = CboPlanoContas1.SelectedItem
        If DatConta1.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas1.BoundText = Mskconta.Text
            CboPlanoContas1.SetFocus
            Exit Sub
        End If
        Mskconta1.Text = CboPlanoContas1.BoundText
    End If
End Sub

Private Sub CmdAlterar_Click()
  Dim XLO_BOOKMARK As Variant
  
  If Not FunVerifica_Permissao("TelaPlanoContas", "3") Then Exit Sub

  XInserir = "A"
  Chave = Adodc1.Recordset.Fields("plco_cd_conta").Value
  FrmPlanoContas.Show vbModal
  If XGB_RESPOSTA Then
    XLO_BOOKMARK = Adodc1.Recordset.Bookmark
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    If XLO_BOOKMARK <= Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.Bookmark = XLO_BOOKMARK
    End If
  End If
  
End Sub

Private Sub CmdCancelar_Click()
    PanSubstituicao.Visible = False
End Sub

Private Sub CmdConfirmar_Click()
    Dim XLO_EXISTE As ADODB.Recordset


    If CboPlanoContas.Text <> "" And CboPlanoContas1.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        DatConta1.Recordset.Bookmark = CboPlanoContas1.SelectedItem
    
        'Alterando as contas de crédito da tabela de lancamentos
        Conexao.Execute "UPDATE Lancamentos SET plco_cd_credito = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                        " WHERE plco_cd_credito = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
                        
        'Alterando as contas de débito da tabela de lancamentos
        Conexao.Execute "UPDATE Lancamentos SET plco_cd_debito = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                        " WHERE plco_cd_debito = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
                        
        'Alterando as contas da tabela de distribuicao
        Conexao.Execute "UPDATE Distribuicao SET plco_cd_conta = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                        " WHERE plco_cd_conta = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
                        
        'Alterando as contas de receita/despesas da tabela de fornecedores/clientes - plccustosforncli
        Conexao.Execute "UPDATE PlcCustoFornCli SET plco_cd_contaRecDesp = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                        " WHERE plco_cd_contaRecDesp = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
                        
        'Alterando as contas da tabela de orcamentos
        Conexao.Execute "UPDATE Orcamento SET plco_cd_conta = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                        " WHERE plco_cd_conta = " & DatConta.Recordset.Fields("plco_cd_conta") & ""

        'Verifica se já existe em relação plano
        SubQOpenRecordset XLO_EXISTE, "SELECT * FROM RelacaoPlanos WHERE plco_cd_conta = " & DatConta1.Recordset.Fields("plco_cd_conta") & "", Estatico
        If XLO_EXISTE.EOF Then
            'Alterando as contas da tabela de RelacaoPlanos
            Conexao.Execute "UPDATE RelacaoPlanos SET plco_cd_conta = " & DatConta1.Recordset.Fields("plco_cd_conta") & "" & _
                            " WHERE plco_cd_conta = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
        End If
        XLO_EXISTE.Close
        Conexao.Execute "DELETE RelacaoPlanos WHERE plco_cd_conta = " & DatConta.Recordset.Fields("plco_cd_conta") & ""
                 
        MsgBox "Substituição Efetuada com Sucesso!", vbOKOnly
    End If
End Sub




Private Sub cmdExport_Click()
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
End Sub

Private Sub CmdImprimir_Click()
  DesabilitaBotoes
  Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Plano de Contas" + "(" + PEmpresa + ")")
  HabilitaBotoes
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdOrcamento_Click()
  Dim XLT_SQL As String
    
  Chave = Adodc1.Recordset.Fields("plco_cd_conta")
  
  If FunNulo(TDBGrid1.Columns("Orçamento")) = "N" Then
    XLT_SQL = "UPDATE PlanoContas SET plco_tx_Orcamento = 'S' WHERE plco_cd_conta = '" & Chave & "'"
  Else
    XLT_SQL = "UPDATE PlanoContas SET plco_tx_Orcamento = 'N' WHERE plco_cd_conta = '" & Chave & "'"
  End If
  Conexao.Execute XLT_SQL
  
  subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  cboLocalizar.BoundText = Chave
  Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
End Sub

Private Sub CmdRetornarCopia_Click()
    PanCopiarContaContabil.Visible = False
    PanCopiarContaContabil.Enabled = False
End Sub

Private Sub CmdSair_Click()
  MdiPrincipal.BarraStatus.Panels(3).Text = ""
  MdiPrincipal.BarraStatus.Panels(1).Text = ""
  MdiPrincipal.MousePointer = vbDefault
  Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub

Private Sub CmdOrdem_Click()
  DesabilitaBotoes
  
  Set Formulario = TelaPlanoContas
  TelaValoresGlobais "P"
  TelaOrdem.Show 1
  TelaValoresGlobais "G"
  HabilitaBotoes
  lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
  If InStr(1, xLocalCampo, ",") > 0 Then
      cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
  Else
      cboLocalizar.ListField = xLocalCampo
  End If
  cboLocalizar.Text = ""
  TDBGrid1.SetFocus
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
  Dim opcao As Integer
  Dim Houve_Erro As Integer
  Dim XLT_CAR As String
  Dim XLL_TAMANHO As Long
  Dim XLT_CONTA As String
  Dim XLL_CONTADOR As Long
  Dim XLO_EXISTE As Object
  Dim Posicao As Variant
  
  If Not FunVerifica_Permissao("TelaPlanoContas", "4") Then Exit Sub
  
  Houve_Erro = False
  
  DesabilitaBotoes
  
  Posicao = Adodc1.Recordset.Bookmark
  
  opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
  
  If opcao = 1 Then  'Confirma exclusão
     On Error GoTo RotuloErro
     'Checar existência de Conta de nível anterior
     XLT_CAR = ""
     XLT_CONTA = Adodc1.Recordset.Fields("plco_cd_estruturado")
     XLL_TAMANHO = Len(XLT_CONTA)
     XLL_CONTADOR = 1
     Do While XLL_CONTADOR <= XLL_TAMANHO
         If Mid(XLT_CONTA, XLL_CONTADOR, 1) = " " Then
             Exit Do
         Else
             XLT_CAR = XLT_CAR & Mid(XLT_CONTA, XLL_CONTADOR, 1)
         End If
         XLL_CONTADOR = XLL_CONTADOR + 1
     Loop
     
     'Verificar se está relacionado a algum fornecedor
     XGT_SQL = "SELECT plco_cd_ContaRecDesp, plco_cd_ContaCusto, plco_cd_ContaProvAdiant FROM PlcCustoFornCli" & _
                  " WHERE plco_cd_ContaRecDesp ='" & Adodc1.Recordset.Fields("plco_cd_conta") & "'" & _
                  " OR plco_cd_ContaCusto ='" & Adodc1.Recordset.Fields("plco_cd_conta") & "'" & _
                  " OR plco_cd_ContaProvAdiant ='" & Adodc1.Recordset.Fields("plco_cd_conta") & "'"
     SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
     If Not XLO_EXISTE.EOF Then
         MsgBox "A conta contábil não pode ser excluída, pois está vinculada a um Fornecedor/Cliente.", vbCritical + vbOKOnly, "ATENÇÃO"
         Exit Sub
     End If
     XLO_EXISTE.Close
     
     XGT_SQL = "SELECT * FROM PlanoContas WHERE plco_cd_estruturado LIKE '" & XLT_CAR & "%' AND plco_cd_estruturado <> '" & XLT_CONTA & "'" & " AND empr_cd_empresa = " & PCodEmpresa
     SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
     If Not XLO_EXISTE.EOF Then
         MsgBox "Existe cadastro de uma conta de nível inferior que necessita ser excluída antes desta exclusão.", vbCritical + vbOKOnly, "ATENÇÃO"
         XLO_EXISTE.Close
         Exit Sub
     End If
     XLO_EXISTE.Close
     'Verificar se está relacionada a alguma Conta Corrente:
     XGT_SQL = "select plco_cd_Conta from PlanoContas where plco_cd_Conta in (select plco_cd_Conta from ContasCorrente) AND plco_cd_Conta = " & Adodc1.Recordset.Fields("plco_cd_conta") & " AND empr_cd_empresa = " & PCodEmpresa
     SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
     If Not XLO_EXISTE.EOF Then
         MsgBox "A conta contábil não pode ser excluída, pois está vinculada a uma Conta Corrente.", vbCritical + vbOKOnly, "ATENÇÃO"
         Exit Sub
     End If
     XLO_EXISTE.Close
     Conexao.BeginTrans
     'Verificar se está relacionada a alguma NotaFiscal:
     XGT_SQL = "select plco_cd_Conta from PlanoContas where plco_cd_Conta in (select plco_cd_Conta from Distribuicao) AND plco_cd_Conta = " & Adodc1.Recordset.Fields("plco_cd_conta") & " AND empr_cd_empresa = " & PCodEmpresa
     SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
     If Not XLO_EXISTE.EOF Then
         MsgBox "A conta contábil não pode ser excluída, pois está vinculada a algum lançamento.", vbCritical + vbOKOnly, "ATENÇÃO"
         Exit Sub
     End If
     XLO_EXISTE.Close

     Conexao.Execute "DELETE FROM PlanoContas WHERE plco_cd_conta = '" & Adodc1.Recordset.Fields("plco_cd_conta") & "'"
     Conexao.CommitTrans
     If Houve_Erro = False Then
        FRM_Quantid = funOperacaoQuantid("-")
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        
        'Posicionando o cursor no próximo ou no anterior
        If Posicao > 1 Then Adodc1.Recordset.Bookmark = Posicao - 1
     
     End If
  End If
    
  HabilitaBotoes
     
  cboLocalizar.Text = ""
  TDBGrid1.SetFocus
  TDBGrid1.Col = 0
  Exit Sub
  
RotuloErro:
  MsgBox "A Conta Contábil não pode ser apagada, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
  Houve_Erro = True
  Resume Next
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  If CmdInserir.Caption = "&Gravar" Then
    MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
  Else
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
  End If
End Sub

Private Sub CmdInserir_Click()
  If Not FunVerifica_Permissao("TelaPlanoContas", "2") Then Exit Sub
  XInserir = "I"
  FrmPlanoContas.Show vbModal
  If XGB_RESPOSTA Then
    MdiPrincipal.BarraStatus.Panels(3).Text = _
      CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    FRM_Quantid = funOperacaoQuantid("+")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    cboLocalizar.Enabled = True
  End If
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  If CmdInserir.Caption = "&Gravar" Then
    MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
  Else
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
  End If
End Sub

Private Sub CmdSubstituicao_Click()

    TelaPlanoContas.MousePointer = vbHourglass
    
    PanSubstituicao.Enabled = True
    PanSubstituicao.Tag = Adodc1.Recordset.Fields("plco_cd_Conta")
    PanSubstituicao.Top = (TDBGrid1.Height - PanSubstituicao.Height) / 2
    PanSubstituicao.Left = (TDBGrid1.Width - PanSubstituicao.Width) / 2
    PanSubstituicao.Caption = " Substituição de Conta Contábil "
    PanSubstituicao.Visible = True
    
    Mskconta.Mask = ""
    Mskconta.Text = ""
    Mskconta.Text = Adodc1.Recordset.Fields("plco_cd_codreduzido")
    CboPlanoContas.BoundText = Mskconta.Text
    
    Mskconta1.Mask = ""
    Mskconta1.Text = ""
        
    'Verificar se já existe lançamentos relacionados a este centro de resultado
    'SubQOpenRecordset XLO_NOTA, "SELECT * FROM Lancamentos " & _
                " WHERE cere_cd_PcrCreditar='" & Adodc1.Recordset.Fields("cere_cd_pcr") & "'" & _
                " OR cere_cd_PcrDebitar='" & Adodc1.Recordset.Fields("cere_cd_pcr") & "'", Estatico
    'XLO_NOTA.Close
    
    TelaPlanoContas.MousePointer = vbDefault
End Sub



Private Sub Command2_Click()

End Sub

Private Sub mskConta_LostFocus()
    If Mskconta.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas.BoundText = Mskconta.Text
        If CboPlanoContas.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta.SetFocus
        End If
    
    End If
End Sub

Private Sub Mskconta1_LostFocus()
    If Mskconta1.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            Mskconta1.Text = Format(Mskconta1.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas1.BoundText = Mskconta1.Text
        If CboPlanoContas1.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta1.SetFocus
        End If
    
    End If
End Sub

Private Sub TDBGrid1_DblClick()
  If Adodc1.Recordset.RecordCount <> 0 Then CmdAlterar_Click
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
  
  ' Indicar em cor vermelha no Plano de Contas se a conta contábil não está vinculada a nenhum código de aglutinação
    If (PEmpresa <> "QUALIDADOS C. E SISTEMAS LTDA SALVADOR" And PEmpresa <> "QUALINFO S. DE INFORMATICA LTDA - EPP SALVADOR") Then
    If TDBGrid1.Columns("SituaçãoValor").CellValue(Bookmark) = "" And TDBGrid1.Columns("Tipo").CellValue(Bookmark) = "A" Then
        RowStyle.ForeColor = vbRed
    End If
  End If
  
  If TDBGrid1.Columns("Orçamento").CellValue(Bookmark) = "S" Then
    RowStyle.ForeColor = vbBlue
  End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaPlanoContas
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
  subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  'Set Formulario = TelaPlanoContas
  If Not PrimeiraVez Then
      TelaValoresGlobais "P"
  End If
  
  PrimeiraVez = False
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Set Formulario = TelaPlanoContas
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaPlanoContas"
    
    xLocalDescricao = "Código Estruturado"
    
    'Associa um banco de dados
    subCarregaDados Adodc1, "", "plco_cd_estruturado", "", "SELECT * FROM ConsGENPlanoContas where empr_cd_empresa=" & PCodEmpresa
    
    '////////////////ROTINA PARA SUBSTITUIÇÃO////////////////////////////
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo " & _
            " WHERE empr_cd_empresa = " & PCodEmpresa & _
            " AND (natu_cd_Natureza = 3 or natu_cd_Natureza = 4) " & _
            " ORDER BY plco_tx_desccontabil", Estatico
            
    subConectarControleDadosNV DatConta1, "SELECT * FROM ConsGENPCcombo " & _
            " WHERE empr_cd_empresa = " & PCodEmpresa & _
            " AND (natu_cd_Natureza = 3 or natu_cd_Natureza = 4) " & _
            " ORDER BY plco_tx_desccontabil", Estatico
    '////////////////////////////////////////////////////////////////////
    
    HabilitaBotoes
    
    filtra_especial = True
    
    TelaValoresGlobais "G"
    PrimeiraVez = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaPlanoContas"
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If Not FunTabelaVazia(Adodc1) Then
        If TDBGrid1.Columns("Tipo").Value = "A" _
            And (TDBGrid1.Columns("Natureza Contábil").Value = "Receita" Or TDBGrid1.Columns("Natureza Contábil").Value = "Despesa" Or Adodc1.Recordset.Fields("plco_tx_classificacao") = "I") Then
            CmdOrcamento.Enabled = True
        Else
            CmdOrcamento.Enabled = False
        End If
    End If
End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, Empresas.empr_tx_Fantasia, Empresas.empr_tx_RazaoSocial, Empresas.empr_tx_CGC " & _
    "FROM Empresas " & _
    "INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_Empresa " & _
    "WHERE func_cd_operador = " & func_cd_operador & " AND Empresas.empr_cd_Empresa <> " & PCodEmpresa & " ORDER BY empr_tx_Fantasia"

    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico

    If Not XLO_EMPRESA.EOF Then
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF

          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")

          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext

        Wend

    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing

End Sub


Private Sub CmdConfimarCopia_Click()
    
    Dim XLI_I As Integer
    Dim XLI_CODEMPRESA As Integer
    Dim XLT_CODESTRUTADOPC As String
    Dim XLT_SQL As String
    Dim XLO_PLANOCONTAS As ADODB.Recordset
    Dim XLI_CODULTIMACONTA As Long
    Dim XLB_TRANSATIVA As Boolean
    Dim XLI_QTDCOPIASCONFIRMADAS As Integer
    
    XLI_QTDCOPIASCONFIRMADAS = 0
     
    On Error GoTo Erro
    
    TelaPlanoContas.MousePointer = vbHourglass
    
    XLB_TRANSATIVA = False
    
    XLT_CODESTRUTADOPC = DatContaCopia.Recordset("plco_cd_estruturado")
    
    XLI_CODULTIMACONTA = CLng(FunPegaUltimo("ulti_cd_planoccr"))
    
    
    Conexao.BeginTrans
    XLB_TRANSATIVA = True
    
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        
        If lsbEmpresas.Selected(XLI_I) Then
              
              XLI_CODEMPRESA = CInt(RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))))
              
              XLT_SQL = "SELECT plco_cd_Estruturado FROM PlanoContas WHERE empr_cd_Empresa = " & XLI_CODEMPRESA & " AND plco_cd_Estruturado = '" & XLT_CODESTRUTADOPC & "'"
              SubQOpenRecordset XLO_PLANOCONTAS, XLT_SQL, Estatico
              
              If XLO_PLANOCONTAS.EOF Then
                

                XLT_SQL = _
                  "INSERT INTO PlanoContas (" & _
                  "  plco_cd_conta, " & _
                  "  plco_cd_CodReduzido, " & _
                  "  plco_cd_estruturado, " & _
                  "  plco_tx_desccontabil, " & _
                  "  plco_tx_recdesp, " & _
                  "  plco_cd_ultnivel, " & _
                  "  plco_tx_tipo, " & _
                  "  empr_cd_empresa, " & _
                  "  plco_nr_TamNivel, " & _
                  "  natu_cd_Natureza, " & _
                  "  plco_cd_EstrutSM, " & _
                  "  plco_tx_orcamento, " & _
                  "  plco_tx_TaxaAdm, " & _
                  "  plco_tx_classificacao, " & _
                  "  plco_bl_BaseCaixa, " & _
                  "  plco_bl_CompoeSldAnterior, " & _
                  "  plco_tx_MemoriaCalculo, " & _
                  "  plco_tx_codrelacionamento, " & _
                  "  plco_tx_formula, " & _
                  "  plco_nr_NaturezaECD, " & _
                  "  plco_tx_EmpObr, " & _
                  "  plco_tx_status ) "
                  
            
                XLT_SQL = XLT_SQL & _
                  "VALUES ('" & _
                    XLI_CODULTIMACONTA & "'," & _
                    "'" & DatContaCopia.Recordset("plco_cd_CodReduzido") & "'," & _
                    "'" & DatContaCopia.Recordset("plco_cd_Estruturado") & "'," & _
                    "'" & DatContaCopia.Recordset("plco_tx_DescContabil") & "'," & _
                    "'" & DatContaCopia.Recordset("plco_tx_RecDesp") & "'," & _
                    DatContaCopia.Recordset("plco_cd_UltNivel") & "," & _
                    "'" & DatContaCopia.Recordset("plco_tx_Tipo") & "'," & _
                    XLI_CODEMPRESA & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_nr_TamNivel")), DatContaCopia.Recordset("plco_nr_TamNivel"), "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("natu_cd_Natureza")), DatContaCopia.Recordset("natu_cd_Natureza"), "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_cd_EstrutSM")), "'" & DatContaCopia.Recordset("plco_cd_EstrutSM") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_Orcamento")), "'" & DatContaCopia.Recordset("plco_tx_Orcamento") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_TaxaAdm")), "'" & DatContaCopia.Recordset("plco_tx_TaxaAdm") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_classificacao")), "'" & DatContaCopia.Recordset("plco_tx_classificacao") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_bl_BaseCaixa")), "'" & DatContaCopia.Recordset("plco_bl_BaseCaixa") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_bl_CompoeSldAnterior")), "'" & DatContaCopia.Recordset("plco_bl_CompoeSldAnterior") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_MemoriaCalculo")), "'" & DatContaCopia.Recordset("plco_tx_MemoriaCalculo") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_codrelacionamento")), "'" & DatContaCopia.Recordset("plco_tx_codrelacionamento") & "'", "null") & "," & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_formula")), "'" & DatContaCopia.Recordset("plco_tx_formula") & "'", "null") & ", " & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_nr_NaturezaECD")), DatContaCopia.Recordset("plco_nr_NaturezaECD"), "null") & ", " & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_EmpObr")), "'" & DatContaCopia.Recordset("plco_tx_EmpObr") & "'", "null") & ", " & _
                    IIf(Not IsNull(DatContaCopia.Recordset("plco_tx_status")), "'" & DatContaCopia.Recordset("plco_tx_status") & "'", "null") & ")"
                                      
                    Conexao.Execute XLT_SQL
                    
                    Call subGuardaUltimo("ulti_cd_planoccr", CLng(XLI_CODULTIMACONTA))
                    XLI_CODULTIMACONTA = XLI_CODULTIMACONTA + 1
                    XLI_QTDCOPIASCONFIRMADAS = XLI_QTDCOPIASCONFIRMADAS + 1
                                    
              Else
              
                MsgBox "Já existe uma conta com o mesmo código estruturado na empresa " & lsbEmpresas.List(XLI_I) & ". A cópia será ignorada para esta empresa.", vbInformation, "INFORMAÇÃO"
                
              End If
             
        End If

    Next XLI_I
    
    TelaPlanoContas.MousePointer = vbDefault
    
    Conexao.CommitTrans
    
    If XLI_QTDCOPIASCONFIRMADAS > 0 Then
        MsgBox "Cópia realizada com sucesso!", vbInformation, "Informação"
    Else
        MsgBox "Nenhuma cópia foi realizada.", vbInformation, "Informação"
    End If
    
    Exit Sub
    
Erro:

  If XLB_TRANSATIVA Then Conexao.RollbackTrans
    MsgBox Err.Number & " - " & Err.Description, vbCritical, "ATENÇÃO"
    TelaPlanoContas.MousePointer = vbDefault
  Exit Sub

End Sub


Private Sub ChkSelecionarEmpresas_Click()

    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I

    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If

End Sub

Private Sub CmdCopiar_Click()
    
    TelaPlanoContas.MousePointer = vbHourglass
    
    PanCopiarContaContabil.Enabled = True
    PanCopiarContaContabil.Top = (TDBGrid1.Height - PanCopiarContaContabil.Height) / 2
    PanCopiarContaContabil.Left = (TDBGrid1.Width - PanCopiarContaContabil.Width) / 2
    PanCopiarContaContabil.Visible = True
    
    lsbEmpresas.Clear
    CarregaListaEmpresas
    ChkSelecionarEmpresas.Value = 0
    ChkSelecionarEmpresas.Caption = "Selecionar todas"
    
    
    subConectarControleDadosNV DatContaCopia, "SELECT ConsGENPCcombo.*, REPLACE(plco_cd_Estruturado,' ','') + ' ' + plco_tx_DescContabil AS DESCCOMBO2 FROM ConsGENPCcombo " & _
            " WHERE empr_cd_empresa = " & PCodEmpresa & _
            " ORDER BY plco_cd_Estruturado", Estatico
    
    MskContaCopia.Mask = ""
    MskContaCopia.Text = ""
    MskContaCopia.Text = Adodc1.Recordset.Fields("plco_cd_codreduzido")
    CboPlanoContasCopia.BoundText = MskContaCopia.Text
    
    TelaPlanoContas.MousePointer = vbDefault
    
End Sub


Private Sub MskContaCopia_LostFocus()
    
    If MskContaCopia.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskContaCopia.Text = Format(MskContaCopia.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContasCopia.BoundText = MskContaCopia.Text
        If CboPlanoContasCopia.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskContaCopia.SetFocus
        End If
    End If
    
End Sub


Private Sub CboPlanoContasCopia_Change()
    If CboPlanoContasCopia.Text <> "" Then
        DatContaCopia.Recordset.Bookmark = CboPlanoContasCopia.SelectedItem
        MskContaCopia.Text = CboPlanoContasCopia.BoundText
    End If
End Sub
