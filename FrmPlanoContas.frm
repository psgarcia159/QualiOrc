VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form FrmPlanoContas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Plano de Contas"
   ClientHeight    =   8190
   ClientLeft      =   6315
   ClientTop       =   3870
   ClientWidth     =   7635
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
   ScaleHeight     =   8190
   ScaleWidth      =   7635
   Begin Threed.SSPanel PanCopiarContaContabilParaCGCRaiz 
      Height          =   4515
      Left            =   0
      TabIndex        =   69
      Top             =   3120
      Visible         =   0   'False
      Width           =   6615
      _Version        =   65536
      _ExtentX        =   11668
      _ExtentY        =   7964
      _StockProps     =   15
      Caption         =   "Deseja Replicar a Conta Contábil para outras filiais?"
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
         Left            =   5385
         TabIndex        =   74
         Top             =   3975
         Width           =   975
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
         Left            =   4080
         TabIndex        =   73
         Top             =   3975
         Width           =   975
      End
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
         Left            =   195
         TabIndex        =   70
         Top             =   960
         Width           =   6255
         Begin VB.CheckBox ChkSelecionarEmpresas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   72
            Top             =   240
            Width           =   2415
         End
         Begin VB.ListBox lsbEmpresas 
            Height          =   2535
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   71
            Top             =   555
            Width           =   6000
         End
      End
      Begin MSAdodcLib.Adodc DatContaCopia 
         Height          =   330
         Left            =   780
         Top             =   4035
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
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
      Begin MSMask.MaskEdBox MskContaCopia 
         Height          =   315
         Left            =   120
         TabIndex        =   75
         Top             =   600
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContasCopia 
         Bindings        =   "FrmPlanoContas.frx":0000
         Height          =   330
         Left            =   1080
         TabIndex        =   76
         Top             =   600
         Width           =   5340
         _ExtentX        =   9419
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
   End
   Begin MSAdodcLib.Adodc DatContaContabilReferencialFCONT 
      Height          =   330
      Left            =   3360
      Top             =   8160
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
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
      Caption         =   "DatContaContabilReferencialFCONT"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc DatCodigoAglutinacao 
      Height          =   375
      Left            =   1560
      Top             =   7680
      Visible         =   0   'False
      Width           =   1560
      _ExtentX        =   2752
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
      Caption         =   "DatCodigoAglutinacao"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   120
      Top             =   7680
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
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
   Begin TabDlg.SSTab tabConta 
      Height          =   7575
      Left            =   0
      TabIndex        =   38
      Top             =   0
      Width           =   7605
      _ExtentX        =   13414
      _ExtentY        =   13361
      _Version        =   393216
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Informaçoes Gerais"
      TabPicture(0)   =   "FrmPlanoContas.frx":001C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LblCodReduzido"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "LblExemplo"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label2"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "LblCodRelacionamento"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "FraClassEmpObr"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "MskPlanoC"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "FraTipo"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "TxtCodReduzido"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "TxtDescricao"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Frame1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "TxtCodRelacionamento"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "fraPlanoContasReferencial"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Frame3"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Frame4"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).ControlCount=   15
      TabCaption(1)   =   "Financeiro"
      TabPicture(1)   =   "FrmPlanoContas.frx":0038
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FraNatureza"
      Tab(1).Control(1)=   "panTaxa"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Orçamento"
      TabPicture(2)   =   "FrmPlanoContas.frx":0054
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "TxtMemoriaCalculo"
      Tab(2).Control(1)=   "FraOrcamento"
      Tab(2).Control(2)=   "Frame2"
      Tab(2).Control(3)=   "FraClassificacao"
      Tab(2).Control(4)=   "PanBaseCaixa"
      Tab(2).Control(5)=   "LblMemoriaCalculo"
      Tab(2).ControlCount=   6
      Begin VB.Frame Frame4 
         Caption         =   "Natureza ECD"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   890
         Left            =   240
         TabIndex        =   66
         Top             =   4270
         Width           =   7155
         Begin VB.ComboBox CboNaturezaECD 
            Height          =   315
            ItemData        =   "FrmPlanoContas.frx":0070
            Left            =   120
            List            =   "FrmPlanoContas.frx":0089
            Style           =   2  'Dropdown List
            TabIndex        =   67
            Top             =   360
            Width           =   6585
         End
         Begin Threed.SSCommand CmdLimparNaturezaECD 
            Height          =   330
            Left            =   6720
            TabIndex        =   68
            Top             =   360
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContas.frx":00D3
            Picture         =   "FrmPlanoContas.frx":0525
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   5280
         TabIndex        =   58
         Top             =   2520
         Width           =   2115
         Begin VB.OptionButton OptInativo 
            Caption         =   "Inativo"
            Height          =   375
            Left            =   1200
            TabIndex        =   60
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton OptAtivo 
            Caption         =   "Ativo"
            Height          =   375
            Left            =   120
            TabIndex        =   59
            Top             =   240
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.Frame fraPlanoContasReferencial 
         Caption         =   "Conta Contábil do Plano Referencial"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   240
         TabIndex        =   55
         Top             =   5300
         Width           =   7155
         Begin MSDataListLib.DataCombo CboContaContabilReferencial 
            Bindings        =   "FrmPlanoContas.frx":0637
            Height          =   330
            Left            =   120
            TabIndex        =   56
            Top             =   600
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "plcr_tx_descricao"
            BoundColumn     =   "plcr_cd_planocontasreferencial"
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
         Begin MSDataListLib.DataCombo CboContaContabilReferencialFCONT 
            Bindings        =   "FrmPlanoContas.frx":0661
            Height          =   330
            Left            =   120
            TabIndex        =   61
            Top             =   1440
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "plcr_tx_descricao"
            BoundColumn     =   "plcr_cd_planocontasreferencial"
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
         Begin Threed.SSCommand CmdLimparContaReferencialSPED 
            Height          =   330
            Left            =   6720
            TabIndex        =   64
            Top             =   600
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContas.frx":0690
            Picture         =   "FrmPlanoContas.frx":0AE2
         End
         Begin Threed.SSCommand CmdLimparContaReferencialFCONT 
            Height          =   330
            Left            =   6720
            TabIndex        =   65
            Top             =   1440
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContas.frx":0BF4
            Picture         =   "FrmPlanoContas.frx":1046
         End
         Begin VB.Label LblContaSped 
            Caption         =   "Conta Contábil FCONT"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   63
            Top             =   1080
            Width           =   1755
         End
         Begin VB.Label LblConta 
            Caption         =   "Conta Contábil SPED"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   57
            Top             =   300
            Width           =   1755
         End
      End
      Begin VB.TextBox TxtMemoriaCalculo 
         Height          =   495
         Left            =   -73935
         MaxLength       =   150
         MultiLine       =   -1  'True
         TabIndex        =   26
         Top             =   1440
         Width           =   6375
      End
      Begin VB.Frame FraOrcamento 
         Caption         =   " Compõe Planilha Orçamentária? "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   870
         Left            =   -74820
         TabIndex        =   51
         Top             =   405
         Width           =   3165
         Begin VB.OptionButton OptOrcNAO 
            Caption         =   "NÃO"
            Height          =   255
            Left            =   1800
            TabIndex        =   19
            Top             =   360
            Value           =   -1  'True
            Width           =   1005
         End
         Begin VB.OptionButton OptOrcSIM 
            Caption         =   "SIM"
            Height          =   255
            Left            =   600
            TabIndex        =   18
            Top             =   360
            Width           =   990
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   " Fórmula para cálculo automático de orçamento: "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404000&
         Height          =   2940
         Left            =   -74865
         TabIndex        =   49
         Top             =   2055
         Width           =   7335
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   "+"
            Height          =   315
            Index           =   0
            Left            =   2100
            TabIndex        =   30
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdInserir 
            Caption         =   "Inserir Conta"
            Height          =   315
            Left            =   180
            TabIndex        =   29
            Top             =   825
            Width           =   1755
         End
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   "-"
            Height          =   315
            Index           =   1
            Left            =   2460
            TabIndex        =   31
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   "x"
            Height          =   315
            Index           =   2
            Left            =   2820
            TabIndex        =   32
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   "/"
            Height          =   315
            Index           =   3
            Left            =   3180
            TabIndex        =   33
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   "("
            Height          =   315
            Index           =   4
            Left            =   3660
            TabIndex        =   34
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdOperacao 
            Appearance      =   0  'Flat
            Caption         =   ")"
            Height          =   315
            Index           =   5
            Left            =   4020
            TabIndex        =   35
            Top             =   825
            Width           =   315
         End
         Begin VB.CommandButton cmdVerificar 
            Caption         =   "Verificar"
            Height          =   270
            Left            =   5265
            TabIndex        =   37
            Top             =   2565
            Width           =   1755
         End
         Begin MSMask.MaskEdBox Mskconta 
            Height          =   330
            Left            =   180
            TabIndex        =   27
            Top             =   450
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboPlanoContas 
            Bindings        =   "FrmPlanoContas.frx":1158
            Height          =   330
            Left            =   1050
            TabIndex        =   28
            Top             =   450
            Width           =   5955
            _ExtentX        =   10504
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
         Begin RichTextLib.RichTextBox rtfFormula 
            Height          =   1365
            Left            =   120
            TabIndex        =   36
            Top             =   1185
            Width           =   6915
            _ExtentX        =   12197
            _ExtentY        =   2408
            _Version        =   393217
            Enabled         =   -1  'True
            HideSelection   =   0   'False
            TextRTF         =   $"FrmPlanoContas.frx":116F
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Lucida Console"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label1 
            Caption         =   "Conta Contábil:"
            Height          =   195
            Left            =   180
            TabIndex        =   50
            Top             =   255
            Width           =   1215
         End
      End
      Begin VB.Frame FraClassificacao 
         Caption         =   "Classificação"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000040&
         Height          =   465
         Left            =   -71550
         TabIndex        =   48
         Top             =   810
         Width           =   4005
         Begin VB.OptionButton OptTDA 
            Caption         =   "TDA"
            Height          =   195
            Left            =   2835
            TabIndex        =   24
            Top             =   210
            Width           =   600
         End
         Begin VB.OptionButton OptInvestimento 
            Caption         =   "Investimento"
            Height          =   195
            Left            =   1395
            TabIndex        =   23
            Top             =   210
            Width           =   1260
         End
         Begin VB.OptionButton OptResultado 
            Caption         =   "Resultado"
            Height          =   195
            Left            =   195
            TabIndex        =   22
            Top             =   210
            Width           =   1020
         End
         Begin Threed.SSCommand CmdLimparRateio 
            Height          =   285
            Left            =   3600
            TabIndex        =   25
            Top             =   135
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   503
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContas.frx":11F2
            Picture         =   "FrmPlanoContas.frx":1644
         End
      End
      Begin VB.TextBox TxtCodRelacionamento 
         Height          =   315
         Left            =   2040
         MaxLength       =   6
         TabIndex        =   3
         Top             =   2115
         Width           =   1335
      End
      Begin VB.Frame FraNatureza 
         Caption         =   "Natureza Financeiro:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   -74760
         TabIndex        =   45
         Top             =   735
         Width           =   6855
         Begin VB.OptionButton OptGenerico 
            Caption         =   "Genérico"
            Height          =   255
            Left            =   360
            TabIndex        =   13
            Top             =   300
            Value           =   -1  'True
            Width           =   1620
         End
         Begin VB.OptionButton OptReceita 
            Caption         =   "Receita"
            Height          =   255
            Left            =   1965
            TabIndex        =   14
            Top             =   300
            Width           =   1620
         End
         Begin VB.OptionButton OptDespesa 
            Caption         =   "Despesa"
            Height          =   255
            Left            =   3570
            TabIndex        =   15
            Top             =   300
            Width           =   1620
         End
         Begin VB.OptionButton OptNenhuma 
            Caption         =   "Nenhuma"
            Height          =   255
            Left            =   5190
            TabIndex        =   16
            Top             =   300
            Width           =   1170
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Natureza Contábil:"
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
         TabIndex        =   44
         Top             =   3360
         Width           =   7155
         Begin VB.OptionButton OptNatuCont 
            Caption         =   "&4 - Despesa"
            Height          =   255
            Index           =   3
            Left            =   5220
            TabIndex        =   10
            Top             =   300
            Width           =   1170
         End
         Begin VB.OptionButton OptNatuCont 
            Caption         =   "&3 - Receita"
            Height          =   255
            Index           =   2
            Left            =   3600
            TabIndex        =   9
            Top             =   300
            Width           =   1320
         End
         Begin VB.OptionButton OptNatuCont 
            Caption         =   "&2 - Passivo"
            Height          =   255
            Index           =   1
            Left            =   1995
            TabIndex        =   8
            Top             =   315
            Width           =   1200
         End
         Begin VB.OptionButton OptNatuCont 
            Caption         =   "&1 - Ativo"
            Height          =   255
            Index           =   0
            Left            =   375
            TabIndex        =   7
            Top             =   300
            Value           =   -1  'True
            Width           =   1080
         End
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   2025
         MaxLength       =   50
         TabIndex        =   2
         Top             =   1695
         Width           =   5430
      End
      Begin VB.TextBox TxtCodReduzido 
         Height          =   315
         Left            =   2025
         MaxLength       =   7
         TabIndex        =   0
         Top             =   855
         Width           =   1320
      End
      Begin VB.Frame FraTipo 
         Caption         =   "Tipo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   39
         Top             =   2520
         Width           =   2625
         Begin VB.OptionButton OptAnalitico 
            Caption         =   "Analítico"
            Height          =   255
            Left            =   240
            TabIndex        =   4
            Top             =   300
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton OptSintetico 
            Caption         =   "Sintético"
            Height          =   255
            Left            =   1560
            TabIndex        =   5
            Top             =   300
            Width           =   1005
         End
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   315
         Left            =   2025
         TabIndex        =   1
         Top             =   1275
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin Threed.SSPanel panTaxa 
         Height          =   675
         Left            =   -74760
         TabIndex        =   46
         Top             =   1635
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   1191
         _StockProps     =   15
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   0
         BevelOuter      =   1
         BevelInner      =   2
         Begin VB.CheckBox ChkTaxaAdm 
            Caption         =   "Taxa de Administração"
            Height          =   315
            Left            =   180
            TabIndex        =   17
            Top             =   180
            Width           =   2385
         End
      End
      Begin Threed.SSPanel PanBaseCaixa 
         Height          =   330
         Left            =   -71550
         TabIndex        =   52
         Top             =   480
         Width           =   3975
         _Version        =   65536
         _ExtentX        =   7011
         _ExtentY        =   582
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   33
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkCompoeSldAnterior 
            Caption         =   "Compõe Saldo Anterior"
            Height          =   225
            Left            =   1710
            TabIndex        =   21
            Top             =   45
            Width           =   2025
         End
         Begin VB.CheckBox ChkBaseCaixa 
            Caption         =   "Base Caixa"
            Height          =   225
            Left            =   225
            TabIndex        =   20
            Top             =   45
            Width           =   1305
         End
      End
      Begin VB.Frame FraClassEmpObr 
         Caption         =   "Classificação:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   3000
         TabIndex        =   54
         Top             =   2520
         Width           =   2145
         Begin VB.ComboBox CboClassEmprObr 
            Height          =   315
            ItemData        =   "FrmPlanoContas.frx":1756
            Left            =   240
            List            =   "FrmPlanoContas.frx":1763
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Label LblMemoriaCalculo 
         Caption         =   "Memória de Cálculo:"
         Height          =   480
         Left            =   -74790
         TabIndex        =   53
         Top             =   1440
         Width           =   795
      End
      Begin VB.Label LblCodRelacionamento 
         Caption         =   "Código Relacionamento:"
         Height          =   375
         Left            =   240
         TabIndex        =   47
         Top             =   2115
         Width           =   2175
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Código Estruturado:"
         Height          =   255
         Left            =   420
         TabIndex        =   43
         Top             =   1335
         Width           =   1545
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Descrição:"
         Height          =   255
         Left            =   450
         TabIndex        =   42
         Top             =   1755
         Width           =   1515
      End
      Begin VB.Label LblExemplo 
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   225
         Left            =   4680
         TabIndex        =   41
         Top             =   1335
         Width           =   2670
      End
      Begin VB.Label LblCodReduzido 
         Alignment       =   1  'Right Justify
         Caption         =   "Código Reduzido:"
         Height          =   255
         Left            =   450
         TabIndex        =   40
         Top             =   915
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   6160
      TabIndex        =   12
      Top             =   7740
      Width           =   1215
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   4800
      TabIndex        =   11
      Top             =   7740
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatContaContabilReferencial 
      Height          =   330
      Left            =   3360
      Top             =   7800
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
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
      Caption         =   "DatContaContabilReferencial"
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
   Begin VB.Label Label5 
      Caption         =   "Conta Contábil FCont"
      Height          =   195
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   1755
   End
End
Attribute VB_Name = "FrmPlanoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

Private Sub CboContaContabilReferencial_Change()
Dim XLO_EXISTE As ADODB.Recordset

If CboContaContabilReferencial.SelectedItem > 0 Then
     XGT_SQL = "SELECT * FROM PlanoContasReferencial WHERE plcr_cd_planocontasreferencial = " & CboContaContabilReferencial.BoundText
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        
    If CboNaturezaECD.ListIndex <> XLO_EXISTE!plcr_nr_Natureza Then
        MsgBox "Essa conta referencial a ser vinculada não possui a mesma natureza contábil da conta contábil da empresa!", vbInformation + vbOKOnly, "ATENÇÃO"
    End If
End If

End Sub

Private Sub cboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
    Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, Empresas.empr_tx_Fantasia, Empresas.empr_tx_RazaoSocial, Empresas.empr_tx_CGC " & _
    "FROM Empresas " & _
    "INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_Empresa " & _
    "WHERE func_cd_operador = " & func_cd_operador & " AND Empresas.empr_cd_Empresa <> " & PCodEmpresa & " AND Empresas.empr_tx_CGC LIKE '%" & Mid(XGT_CGC, 1, 10) & "%' ORDER BY empr_tx_Fantasia"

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

Private Sub ChkBaseCaixa_Click()
    If ChkBaseCaixa.Value = 1 Then
        FraOrcamento.Enabled = True
        OptOrcNAO.Enabled = True
        OptOrcSIM.Enabled = True
    ElseIf OptNatuCont(0).Value = True Or OptNatuCont(1).Value = True Then
        FraOrcamento.Enabled = False
        OptOrcNAO.Enabled = False
        OptOrcSIM.Enabled = False
    End If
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

Private Sub CmdConfirmar_Click()
  Dim XLT_CLASSIFICACAO         As String
  Dim XLT_ULTCR                 As String
  Dim XLI_ULTNIVEL              As Integer
  Dim XLI_TAMNIVEL              As Integer
  Dim XLT_Natureza              As String
  Dim XLT_TIPO                  As String
  Dim XLT_CLASS_EMPROBRA        As String * 1 'Declarada em 09/06/2008 - Patrícia
  Dim XLT_ORCAMENTO             As String
  Dim XLT_NIVELSUP              As String
  Dim XLT_CODESTRUTSM           As String           'Código Estruturado sem máscara
  Dim XLO_EXISTE                As ADODB.Recordset
  Dim XLI_NATUCONT              As Integer          'Guarda a natureza contábil da conta
  Dim XLT_TAXAADM               As String
  Dim XLB_TRANSATIVA            As Boolean
  Dim XLT_BASECAIXA             As String           'Indica se a conta é Base Caixa (Compõe o relatório de fluxo de caixa
  Dim XLT_SLDANTERIOR           As String           'Indica se a conta irá compor o saldo anterior (relatório de fluxo de caixa
  Dim VLT_MSKPADRAO()           As String
  Dim VLT_MSKDIGITADA()         As String
  Dim x As Integer
  
  On Error GoTo Erro
    
  XLB_TRANSATIVA = False
  
 'Validação da Máscara
  VLT_MSKPADRAO() = Split(pPlanoCmascara, ".")
  VLT_MSKDIGITADA() = Split(MskPlanoC, ".")
  
  For x = LBound(VLT_MSKPADRAO) To UBound(VLT_MSKPADRAO)
      If Trim(VLT_MSKDIGITADA(x)) <> "" Then
          If Len(VLT_MSKPADRAO(x)) <> Len(Trim(VLT_MSKDIGITADA(x))) Then
               MsgBox "Máscara Inválida!", vbCritical + vbOKOnly, "ATENÇÃO"
               Exit Sub
          End If
      End If
  Next

  'Verifica se uma conta anterior já foi cadastrada
  XLT_NIVELSUP = FunVerificaContaAnt(MskPlanoC.Text)
  'Mid(XLT_NIVELSUP, Len(XLT_NIVELSUP), 1) = " "
  
  If XLT_NIVELSUP <> "" Then
    XGT_SQL = "SELECT * FROM PlanoContas WHERE plco_cd_estruturado = '" & XLT_NIVELSUP & "'"
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
    If XLO_EXISTE.EOF Then
      MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPlanoC.SetFocus
      XLO_EXISTE.Close
      Exit Sub
    End If
    XLO_EXISTE.Close
  End If
    
  'Função para verificar preenchimento dos campos obrigatórios
  'Codigo estruturado
  MskPlanoC.PromptInclude = False
  If MskPlanoC.Text = "" Or TxtDescricao.Text = "" Or TxtCodReduzido.Text = "" Then
      MsgBox "O preenchimento dos campos Código Estrutural, Código Reduzido e Descrição são obrigatórios.", vbCritical + vbOKOnly, "ATENÇÃO"
      Exit Sub
  End If
  XLT_CODESTRUTSM = MskPlanoC.Text
  MskPlanoC.PromptInclude = True
    
  'Conta contábil já cadastrada
  If XInserir = "I" Then
    XGT_SQL = _
      "SELECT * FROM PlanoContas WHERE " & _
      "(plco_cd_estruturado = '" & MskPlanoC.Text & _
      "' and empr_cd_empresa =" & PCodEmpresa & _
      ") or (plco_cd_CodReduzido = '" & TxtCodReduzido.Text & _
      "' and empr_cd_empresa =" & PCodEmpresa & ")"
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
    If Not XLO_EXISTE.EOF Then
      MsgBox "O Código Estrutural ou o Código Reduzido já foram cadastrados. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPlanoC.SetFocus
      XLO_EXISTE.Close
      Exit Sub
    End If
    XLO_EXISTE.Close
  End If
  
  'Verifica se a fórmula esta correta
  subVerificarFormula rtfFormula.Text
          
  XLI_ULTNIVEL = FunDefineUltimoNivel(MskPlanoC.Text)
  XLI_TAMNIVEL = FunTamanhoNivel(MskPlanoC.Text, XLI_ULTNIVEL)
    
  'Tipo da conta
  If OptAnalitico Then
      XLT_TIPO = "A"
  Else 'Sintético
      XLT_TIPO = "S"
  End If
    
'*****Inserido em 09/06/2008 - Patrícia****
  'Classificação da Conta - Se é conta de Empreendimento ou de Obra
  If CboClassEmprObr.ListIndex = 1 Then
        XLT_CLASS_EMPROBRA = "E"
  ElseIf CboClassEmprObr.ListIndex = 2 Then
        XLT_CLASS_EMPROBRA = "O"
       Else
        XLT_CLASS_EMPROBRA = ""
  End If
'********************************************


  'Natureza Contábil
  If OptNatuCont(0).Value Then
    XLI_NATUCONT = 1
  ElseIf OptNatuCont(1).Value Then
    XLI_NATUCONT = 2
  ElseIf OptNatuCont(2).Value Then
    XLI_NATUCONT = 3
  ElseIf OptNatuCont(3).Value Then
    XLI_NATUCONT = 4
  End If
  
  'Natureza Financeira
  If OptNenhuma Then
    XLT_Natureza = "N"
  ElseIf OptReceita Then
    XLT_Natureza = "R"
  ElseIf OptDespesa Then
    XLT_Natureza = "D"
  Else 'Genérico
    XLT_Natureza = "G"
  End If
    
  'Taxa Administrativa
  If ChkTaxaAdm.Value = 1 Then
    XLT_TAXAADM = "S"
  Else
    XLT_TAXAADM = ""
  End If
  
  'Planilha orçamentária
  If OptOrcSIM Then
    XLT_ORCAMENTO = "S"
  Else
    XLT_ORCAMENTO = "N"
  End If
    
  'Classificação
  If OptResultado Then
    XLT_CLASSIFICACAO = "R"
  ElseIf OptInvestimento Then
    XLT_CLASSIFICACAO = "I"
  ElseIf OptTDA Then
    XLT_CLASSIFICACAO = "TDA"
  End If
  
  'Base Caixa
  If ChkBaseCaixa.Value = 1 Then
    XLT_BASECAIXA = "S"
  Else
    XLT_BASECAIXA = "N"
  End If
  
  'Saldo Anterior
  If ChkCompoeSldAnterior.Value = 1 Then
    XLT_SLDANTERIOR = "S"
  Else
    XLT_SLDANTERIOR = "N"
  End If
    
  Conexao.BeginTrans
  XLB_TRANSATIVA = True
  If XInserir = "I" Then
    XLT_ULTCR = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
    Call subGuardaUltimo("ulti_cd_planoccr", CLng(XLT_ULTCR))
    'Inserido o campo cere_tx_EmpObr em 09/06/08 - Patrícia
    XGT_SQL = _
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
      "  plcr_cd_planocontasreferencial, " & _
      "  plcr_cd_planocontasreferencialFCONT, " & _
      "  plco_nr_NaturezaECD, plco_tx_EmpObr, " & _
      "  plco_tx_status ) "
      
      

    XGT_SQL = XGT_SQL & _
      "VALUES ('" & _
        XLT_ULTCR & "'," & _
        "'" & TxtCodReduzido.Text & "'," & _
        "'" & MskPlanoC.Text & "'," & _
        "'" & TxtDescricao.Text & "'," & _
        "'" & XLT_Natureza & "'," & _
        XLI_ULTNIVEL & "," & _
        "'" & XLT_TIPO & "'," & _
        PCodEmpresa & "," & _
        XLI_TAMNIVEL & "," & _
        XLI_NATUCONT & "," & _
        "'" & XLT_CODESTRUTSM & "'," & _
        "'" & XLT_ORCAMENTO & "'," & _
        "'" & XLT_TAXAADM & "'," & _
        "'" & XLT_CLASSIFICACAO & "'," & _
        "'" & XLT_BASECAIXA & "'," & _
        "'" & XLT_SLDANTERIOR & "'," & _
        "'" & TxtMemoriaCalculo.Text & "'," & _
        "'" & TxtCodRelacionamento.Text & "'," & _
        "'" & rtfFormula.Text & "', " & _
        FunNuloBanco(CboContaContabilReferencial.BoundText) & ", " & FunNuloBanco(CboContaContabilReferencialFCONT.BoundText) & ", " & _
        "" & FunNuloBanco(CboNaturezaECD.ItemData(IIf(CboNaturezaECD.ListIndex = -1, 0, CboNaturezaECD.ListIndex))) & ",'" & FunNulo(XLT_CLASS_EMPROBRA) & "', " & _
        "'" & IIf(OptAtivo.Value = 0, "I", "A") & "')"
        
        Conexao.Execute XGT_SQL
        
        If MsgBox("Conta Contabil criada com sucesso, deseja replicar para Filiais?", vbYesNo, "Replicar para Filiais") = vbYes Then  'COPIAR PARA EMPRESA COM MESMO CGCRAIZ

            PanCopiarContaContabilParaCGCRaiz.Enabled = True
            PanCopiarContaContabilParaCGCRaiz.Top = (FrmPlanoContas.Height - PanCopiarContaContabilParaCGCRaiz.Height) / 2
            PanCopiarContaContabilParaCGCRaiz.Left = (FrmPlanoContas.Width - PanCopiarContaContabilParaCGCRaiz.Width) / 2
            PanCopiarContaContabilParaCGCRaiz.Visible = True

            lsbEmpresas.Clear
            CarregaListaEmpresas
            ChkSelecionarEmpresas.Value = 0
            ChkSelecionarEmpresas.Caption = "Selecionar todas"
            subConectarControleDadosNV DatContaCopia, "SELECT ConsGENPCcombo.*, REPLACE(plco_cd_Estruturado,' ','') + ' ' + plco_tx_DescContabil AS DESCCOMBO2 FROM ConsGENPCcombo " & _
                " WHERE empr_cd_empresa = " & PCodEmpresa & _
                " AND plco_cd_codreduzido = " & TxtCodReduzido.Text & _
                " ORDER BY plco_cd_Estruturado", Estatico
                
                MskContaCopia.Mask = ""
                MskContaCopia.Text = ""
                MskContaCopia.Text = DatContaCopia.Recordset.Fields("plco_cd_codreduzido")
                CboPlanoContasCopia.BoundText = MskContaCopia.Text
           
        End If
              

  Else 'Alteração
        'Inserido o campo cere_tx_EmpObr em 09/06/08 - Patrícia
    XGT_SQL = _
      "UPDATE PlanoContas SET " & _
      " plco_tx_desccontabil = '" & FunNulo(TxtDescricao.Text) & "'," & _
      " plco_cd_EstrutSM = '" & XLT_CODESTRUTSM & "'," & _
      " plco_cd_estruturado =  '" & MskPlanoC.Text & "'," & _
      " plco_tx_tipo = '" & XLT_TIPO & "'," & _
      " natu_cd_Natureza = " & CStr(XLI_NATUCONT) & "," & _
      " plco_tx_recdesp = '" & XLT_Natureza & "'," & _
      " plco_tx_orcamento = '" & XLT_ORCAMENTO & "'," & _
      " plco_tx_TaxaAdm = '" & FunNulo(XLT_TAXAADM) & "', " & _
      " plco_tx_classificacao = '" & (XLT_CLASSIFICACAO) & "', " & _
      " plco_bl_BaseCaixa = '" & XLT_BASECAIXA & "', " & _
      " plco_bl_CompoeSldAnterior = '" & XLT_SLDANTERIOR & "', " & _
      " plco_tx_MemoriaCalculo = '" & TxtMemoriaCalculo.Text & "', " & _
      " plco_tx_codrelacionamento = '" & FunNulo(Trim(TxtCodRelacionamento.Text)) & "', " & _
      " plco_tx_formula = " & funNuloString(rtfFormula.Text) & ",  " & _
      " plcr_cd_planocontasreferencial = " & FunNuloBanco(CboContaContabilReferencial.BoundText) & ",  " & _
      " plcr_cd_planocontasreferencialFCONT = " & FunNuloBanco(CboContaContabilReferencialFCONT.BoundText) & ",  " & _
      " plco_nr_NaturezaECD = " & FunNuloBanco(CboNaturezaECD.ItemData(IIf(CboNaturezaECD.ListIndex = -1, 0, CboNaturezaECD.ListIndex))) & ", plco_tx_EmpObr = '" & FunNulo(XLT_CLASS_EMPROBRA) & "'," & _
      " plco_tx_status = '" & IIf(OptAtivo.Value = 0, "I", "A") & "'" & _
      " WHERE plco_cd_conta = '" & Chave & "'"

      
      Conexao.Execute XGT_SQL
  End If
  
  
  Conexao.CommitTrans
    
'  XGB_RESPOSTA = True
'  Unload Me
  Exit Sub
    XGB_RESPOSTA = True
    Unload Me

Erro:
  If XLB_TRANSATIVA Then Conexao.RollbackTrans
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "ATENÇÃO"
  Exit Sub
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


Private Sub CmdInserir_Click()
  subRtfInsereTexto "<" & DatConta.Recordset("plco_cd_Estruturado").Value & ">", vbBlue
End Sub

Private Sub CmdLimparContaReferencialFCONT_Click()
     CboContaContabilReferencialFCONT.BoundText = 0
    CboContaContabilReferencialFCONT.Text = ""
End Sub

Private Sub CmdLimparContaReferencialSPED_Click()
    CboContaContabilReferencial.BoundText = 0
    CboContaContabilReferencial.Text = ""
End Sub

Private Sub CmdLimparNaturezaECD_Click()
    CboNaturezaECD.ListIndex = 0
End Sub

Private Sub CmdLimparRateio_Click()
OptResultado.Value = False
OptInvestimento.Value = False
OptTDA.Value = False
End Sub

Private Sub cmdOperacao_Click(Index As Integer)
  Select Case Index
  Case 0
    subRtfInsereTexto "+", RGB(0, 128, 0)
  Case 1
    subRtfInsereTexto "-", RGB(0, 128, 0)
  Case 2
    subRtfInsereTexto "*", RGB(0, 128, 0)
  Case 3
    subRtfInsereTexto "/", RGB(0, 128, 0)
  Case 4
    subRtfInsereTexto "(", RGB(0, 128, 0)
  Case 5
    subRtfInsereTexto ")", RGB(0, 128, 0)
  End Select
End Sub

Private Sub CmdRetornarCopia_Click()
    PanCopiarContaContabilParaCGCRaiz.Visible = False
    PanCopiarContaContabilParaCGCRaiz.Enabled = False
End Sub

Private Sub CmdSair_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub Form_Load()
  Dim XLO_RSCONTA As New ADODB.Recordset
  Dim XLO_NOTA As New ADODB.Recordset

    
  subConectarControleDadosNV DatConta, _
    "SELECT * FROM ConsGENPCcombo " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plco_tx_tipo = 'A' " & _
    "ORDER BY plco_tx_desccontabil", _
    Estatico
    
     XGT_SQL = _
        "SELECT plcr_cd_planocontasreferencial, plcr_tx_codigoestruturado, plcr_tx_codigoestruturado + ' - ' +  plcr_tx_descricao plcr_tx_descricao " & vbCrLf & _
        "FROM " & vbCrLf & _
        "PlanoContasReferencial " & vbCrLf & _
        "WHERE (plcr_dt_fimvalidade IS NULL OR plcr_dt_fimvalidade <= CAST(FLOOR(CAST( getdate() AS float)) AS datetime)) " & vbCrLf & _
        "AND (plcr_tx_modelo = 'ECD') " & vbCrLf & _
        "AND convert(decimal(18,2), plcr_tx_versao) = (select distinct max(convert(decimal(18,2), plcr_tx_versao)) from PlanoContasReferencial PR WHERE plcr_tx_modelo = 'ECD' " & _
        "AND plcr_nr_tipoplano = ISNULL((SELECT empr_nr_TipoPlanoReferencial FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa & "),0) AND PR.plcr_tx_codigoestruturado = PlanoContasReferencial.plcr_tx_codigoestruturado)  " & vbCrLf & _
        "AND plcr_nr_tipoplano = ISNULL((SELECT empr_nr_TipoPlanoReferencial FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa & "),0) " & _
        "ORDER BY plcr_tx_codigoestruturado "
  subConectarControleDadosNV DatContaContabilReferencial, XGT_SQL, Estatico
  
    XGT_SQL = _
        "SELECT plcr_cd_planocontasreferencial, plcr_tx_codigoestruturado, plcr_tx_codigoestruturado + ' - ' +  plcr_tx_descricao plcr_tx_descricao " & vbCrLf & _
        "FROM " & vbCrLf & _
        "PlanoContasReferencial " & vbCrLf & _
        "WHERE (plcr_dt_fimvalidade IS NULL OR plcr_dt_fimvalidade <= CAST(FLOOR(CAST( getdate() AS float)) AS datetime)) " & vbCrLf & _
        "AND (plcr_tx_modelo = 'FCONT') " & vbCrLf & _
        "AND convert(decimal(18,2), plcr_tx_versao) = (select distinct max(convert(decimal(18,2), plcr_tx_versao)) from PlanoContasReferencial WHERE plcr_tx_modelo = 'FCONT')  " & vbCrLf & _
        "ORDER BY plcr_tx_codigoestruturado "
  subConectarControleDadosNV DatContaContabilReferencialFCONT, XGT_SQL, Estatico
   
  PanCopiarContaContabilParaCGCRaiz.Visible = False
  MskPlanoC.Mask = pPlanoCmascara
  LblExemplo.Caption = "(Ex.: " & pPlanoCmascara & ")"

  If XInserir = "I" Then
    Caption = "Cadastro de Conta Contábil"
  Else
    Caption = "Alteração de Conta Contábil"
  
    'Verificar se já existe lançamentos relacionados a esta conta
    SubQOpenRecordset XLO_NOTA, _
      "SELECT * FROM Lancamentos " & _
      "WHERE plco_cd_Credito = '" & Chave & "'" & _
      "  OR plco_cd_Debito = '" & Chave & "'", Estatico
    If Not XLO_NOTA.EOF Then
      'FraTipo.Enabled = False
      'MskPlanoC.Enabled = False
    Else
      'FraTipo.Enabled = True
    End If
    XLO_NOTA.Close
    TxtCodReduzido.Enabled = False
    
    Set XLO_RSCONTA = Conexao.Execute( _
      "SELECT * FROM PlanoContas " & _
      "WHERE plco_cd_conta = " & Chave)
    'Codigo reduzido
    TxtCodReduzido.Text = XLO_RSCONTA("plco_cd_CodReduzido").Value
    'Codigo estruturado
    MskPlanoC.PromptInclude = False
    MskPlanoC.Text = XLO_RSCONTA("plco_cd_estruturado").Value
    MskPlanoC.PromptInclude = True
    'Descricao
    TxtDescricao.Text = XLO_RSCONTA("plco_tx_DescContabil").Value
    
    'Relacionamento
    TxtCodRelacionamento.Text = FunNulo(XLO_RSCONTA("plco_tx_codrelacionamento").Value)
    
    'Taxa de Administração
    If XLO_RSCONTA("plco_tx_taxaadm") = "S" Then
        Me.ChkTaxaAdm.Value = 1
    Else
        Me.ChkTaxaAdm.Value = 0
    End If
    
    'Tipo de conta (Analítico / Sintético)
    If XLO_RSCONTA("plco_tx_tipo").Value = "A" Then
      OptAnalitico.Value = True
    Else
      OptSintetico.Value = True
    End If
       
    'Classificação Empreendimento/Obra - Inserido em 09/06/08 - Patrícia
    If FunNulo(XLO_RSCONTA("plco_tx_EmpObr")) = "E" Then
        CboClassEmprObr.Text = "Empreendimento"
    ElseIf FunNulo(XLO_RSCONTA("plco_tx_EmpObr")) = "O" Then
        CboClassEmprObr.Text = "Obra"
    End If
    
    If IsNull(XLO_RSCONTA("plcr_cd_planocontasreferencial")) Then
        CboContaContabilReferencial.Text = ""
    Else
        CboContaContabilReferencial.BoundText = XLO_RSCONTA("plcr_cd_planocontasreferencial")
    End If
    
     If IsNull(XLO_RSCONTA("plcr_cd_planocontasreferencialFCONT")) Then
        CboContaContabilReferencialFCONT.Text = ""
    Else
        CboContaContabilReferencialFCONT.BoundText = XLO_RSCONTA("plcr_cd_planocontasreferencialFCONT")
    End If
       
    'Natureza
    If Not IsNull(XLO_RSCONTA("natu_cd_Natureza")) Then
        OptNatuCont(XLO_RSCONTA("natu_cd_Natureza").Value - 1).Value = True
    End If
    'Natureza Financeiro
    If XLO_RSCONTA("plco_tx_recdesp").Value = "G" Then
      OptGenerico.Value = True
    ElseIf XLO_RSCONTA("plco_tx_recdesp").Value = "R" Then
      OptReceita.Value = True
    ElseIf XLO_RSCONTA("plco_tx_recdesp").Value = "D" Then
      OptDespesa.Value = True
    Else
      OptNenhuma.Value = True
    End If
   

    'Planilha Orçamentária
    If XLO_RSCONTA("plco_tx_Orcamento").Value = "S" Then
      OptOrcSIM.Value = True
    Else
      OptOrcSIM.Value = False
    End If
     
    'Classificação
    If XLO_RSCONTA("plco_tx_classificacao").Value = "R" Then
      OptResultado.Value = True
    ElseIf XLO_RSCONTA("plco_tx_classificacao").Value = "I" Then
      OptInvestimento.Value = True
    ElseIf XLO_RSCONTA("plco_tx_classificacao").Value = "TDA" Then
      OptTDA.Value = True
    End If
    
    'Base Caixa
    If XLO_RSCONTA("plco_bl_BaseCaixa").Value = "S" Then
      ChkBaseCaixa.Value = 1
    Else
      ChkBaseCaixa.Value = 0
    End If
    If XLO_RSCONTA("plco_bl_CompoeSldAnterior").Value = "S" Then
      ChkCompoeSldAnterior.Value = 1
    Else
      ChkCompoeSldAnterior.Value = 0
    End If
    TxtMemoriaCalculo.Text = FunNulo(XLO_RSCONTA("plco_tx_MemoriaCalculo").Value)
    
    'Fórmula
    rtfFormula.Text = FunNulo(XLO_RSCONTA("plco_tx_formula").Value)
    subFormataFormula
    
    If Not IsNull(XLO_RSCONTA("plco_tx_status").Value) And XLO_RSCONTA("plco_tx_status").Value = "A" Then
        OptAtivo.Value = True
    Else
        OptInativo.Value = True
    End If
    
    If Not IsNull(XLO_RSCONTA("plco_nr_NaturezaECD").Value) Then
    
        CboNaturezaECD.ListIndex = IndiceCboNaturezaECD(XLO_RSCONTA("plco_nr_NaturezaECD").Value)
    Else
        CboNaturezaECD.ListIndex = 0
        
    End If
    
    
    XLO_RSCONTA.Close
  End If
    
  'Verifica o nome da aplicação
  If XInserir = "A" Then
       If XGT_NomeAplic = "QUALIORC" Then
           tabConta.Tab = 2
           tabConta.TabEnabled(0) = False
           tabConta.TabEnabled(1) = False
       End If
  End If

'**Inicio - Larissa Moura 28/05/08
    'Desabilita a opção de mudar o tipo da conta contábil
    FraTipo.Enabled = False
    OptAnalitico.Enabled = False
    OptSintetico.Enabled = False
'**Fim - Larissa Moura 28/05/08
End Sub

Private Sub mskConta_LostFocus()
  If Mskconta.Text <> "" Then
    CboPlanoContas.BoundText = Mskconta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      Mskconta.SetFocus
    End If
  End If
End Sub

Private Function IndiceCboNaturezaECD(codigo As Integer) As Integer
    
    Dim indice As Integer
    indice = 0
    
    Select Case codigo
        Case 1
            indice = 1
        Case 2
            indice = 2
        Case 3
            indice = 3
        Case 4
             indice = 4
        Case 5
             indice = 5
        Case 9
             indice = 6
    End Select
    
    IndiceCboNaturezaECD = indice
    
End Function


Private Sub MskPlanoC_LostFocus()
    Dim VLT_MSKDIGITADA() As String
    Dim x As Integer

    VLT_MSKDIGITADA() = Split(MskPlanoC, ".")

    For x = LBound(VLT_MSKDIGITADA) To UBound(VLT_MSKDIGITADA)
        If Trim(VLT_MSKDIGITADA(x)) = "" Then
            OptSintetico.Value = True
            Exit Sub
        End If
    Next
    
    OptAnalitico.Value = True
End Sub

Private Sub OptInvestimento_Click()
    If OptInvestimento.Value = True Then
        FraOrcamento.Enabled = True
        OptOrcNAO.Enabled = True
        OptOrcSIM.Enabled = True
    End If
End Sub

Private Sub OptNatuCont_Click(Index As Integer)
  If Index = 2 Or Index = 3 Then
    FraOrcamento.Enabled = True
    OptOrcNAO.Enabled = True
    OptOrcSIM.Enabled = True
  Else
    FraOrcamento.Enabled = False
    OptOrcNAO.Enabled = False
    OptOrcSIM.Enabled = False
  End If
End Sub

Private Sub OptResultado_Click()
    If OptNatuCont(0).Value = True Or OptNatuCont(1).Value = True Then
        FraOrcamento.Enabled = False
        OptOrcNAO.Enabled = False
        OptOrcSIM.Enabled = False
    End If
End Sub

Private Sub OptTDA_Click()
    If OptNatuCont(0).Value = True Or OptNatuCont(1).Value = True Then
        FraOrcamento.Enabled = False
        OptOrcNAO.Enabled = False
        OptOrcSIM.Enabled = False
    End If
End Sub

Private Sub rtfFormula_KeyPress(KeyAscii As Integer)
  If Not ((KeyAscii = 43) Or _
    (KeyAscii = 45) Or _
    (KeyAscii = 42) Or _
    (KeyAscii = 47) Or _
    (KeyAscii = 40) Or _
    (KeyAscii = 41) Or _
    ((KeyAscii >= 48) And (KeyAscii <= 57))) Then KeyAscii = 0
End Sub

'Private Sub SSCEmpreendimento_Click(Value As Integer)
'  If SSCEmpreendimento.Value = True Then
'        SSCObra.Enabled = False
'  Else
'        SSCObra.Enabled = True
'  End If

'End Sub

'Private Sub SSCObra_Click(Value As Integer)
'  If SSCObra.Value = True Then
'        SSCEmpreendimento.Enabled = False
'  Else
'        SSCEmpreendimento.Enabled = True
'  End If

'End Sub

Private Sub TxtCodReduzido_LostFocus()
  If TxtCodReduzido.Text <> "" And Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
    TxtCodReduzido.Text = Format(TxtCodReduzido.Text, XGT_MSKCODREDUZIDO)
  End If
End Sub

Private Sub subFormataFormula()
  Dim XLI_POSINI As Integer, XLI_POSFIN As Integer
  Dim XLT_TEXTO As String

  XLI_POSINI = 0
  XLI_POSFIN = 0
  XLT_TEXTO = rtfFormula.Text
  
  While XLI_POSINI < Len(XLT_TEXTO)
    Select Case Mid(XLT_TEXTO, XLI_POSINI + 1, 1)
    Case "<"
      While Mid(XLT_TEXTO, XLI_POSFIN + 1, 1) <> ">"
        XLI_POSFIN = XLI_POSFIN + 1
      Wend
      subRtfColorir XLI_POSINI, XLI_POSFIN + 1, vbBlue
    Case ">"
      While Mid(XLT_TEXTO, XLI_POSFIN + 1, 1) <> "<"
        XLI_POSFIN = XLI_POSFIN + 1
      Wend
      subRtfColorir XLI_POSINI, XLI_POSFIN + 1, vbBlue
    Case "(", ")", "+", "-", "*", "/"
      XLI_POSFIN = XLI_POSINI
      subRtfColorir XLI_POSINI, XLI_POSFIN + 1, RGB(0, 128, 0)
    Case Else
    End Select
    XLI_POSFIN = XLI_POSFIN + 1
    XLI_POSINI = XLI_POSFIN
  Wend
End Sub

Private Sub cmdVerificar_Click()
  On Error GoTo Erro
  subVerificarFormula rtfFormula.Text
  MsgBox "A fórmula está correta", vbInformation, "Verificação de Fórmula"
  Exit Sub
  
Erro:
  MsgBox Err.Description, vbCritical, "Sintaxe Incorreta"
End Sub

Private Sub subRtfInsereTexto(XLT_TEXTO As String, XLI_COR As Long)
  Dim XLI_LEN As Integer, XLI_START As Integer
  Dim XLT_CHAR As String

  With rtfFormula
    XLI_LEN = Len(XLT_TEXTO)
    XLI_START = .SelStart
    XLT_CHAR = Mid(.Text, XLI_START + 1, 1)
    While (XLT_CHAR <> "") And (XLT_CHAR <> "<") And (XLT_CHAR <> "+") _
    And (XLT_CHAR <> "-") And (XLT_CHAR <> "*") And (XLT_CHAR <> "/") _
    And (XLT_CHAR <> "(") And (XLT_CHAR <> ")")
      XLI_START = XLI_START + 1
      XLT_CHAR = Mid(.Text, XLI_START + 1, 1)
      .SelStart = XLI_START
    Wend
    .SelText = XLT_TEXTO
    .SelStart = .SelStart - XLI_LEN
    .SelLength = XLI_LEN
    .SelColor = XLI_COR
    .SelStart = .SelStart + .SelLength
  End With
End Sub

Private Sub subRtfColorir(XLI_INICIO As Integer, XLI_FIM As Integer, XLI_COR As Long)
  rtfFormula.SelStart = XLI_INICIO
  rtfFormula.SelLength = XLI_FIM - XLI_INICIO
  rtfFormula.SelColor = XLI_COR
  rtfFormula.SelStart = XLI_FIM
End Sub

Private Sub subRtfSubstituirConta(ByRef XLT_TEXTO As String)
  'Substitui <xxx.xx.xxx> por valores inteiros para serem calculados no SQL
  
  Dim XLI_POSINI As Integer, XLI_POSFIN As Integer, XLI_LEN As Integer
  
  XLI_POSINI = 0
  XLI_POSFIN = 0
  XLI_LEN = Len(XLT_TEXTO)
  
  While XLI_POSINI < XLI_LEN
    If Mid(XLT_TEXTO, XLI_POSINI + 1, 1) = "<" Then
      While Mid(XLT_TEXTO, XLI_POSFIN + 1, 1) <> ">"
        XLI_POSFIN = XLI_POSFIN + 1
      Wend
      XLT_TEXTO = Left(XLT_TEXTO, XLI_POSINI) & "1" & Right(XLT_TEXTO, XLI_LEN - XLI_POSFIN - 1)
      XLI_POSINI = 0
      XLI_POSFIN = 0
      XLI_LEN = Len(XLT_TEXTO)
    Else
      XLI_POSFIN = XLI_POSFIN + 1
      XLI_POSINI = XLI_POSFIN
    End If
  Wend
End Sub

Private Sub subVerificarFormula(ByVal XLT_TEXTO As String)
  If XLT_TEXTO = "" Then Exit Sub
  subRtfSubstituirConta XLT_TEXTO
  Conexao.Execute "SELECT " & XLT_TEXTO
End Sub
