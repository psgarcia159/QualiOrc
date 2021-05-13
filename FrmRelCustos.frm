VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCustos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Demonstrativo de Custo por Conta"
   ClientHeight    =   5520
   ClientLeft      =   1500
   ClientTop       =   2055
   ClientWidth     =   11295
   Icon            =   "FrmRelCustos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5520
   ScaleWidth      =   11295
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraAcumulado 
      Caption         =   "Acumulado desde:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   5850
      TabIndex        =   42
      Top             =   1680
      Visible         =   0   'False
      Width           =   5205
      Begin MSComCtl2.DTPicker dtpAcumulado 
         Height          =   315
         Left            =   2220
         TabIndex        =   11
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM/yyyy"
         Format          =   104988675
         CurrentDate     =   38200
      End
      Begin VB.Label Label1 
         Caption         =   "Mês/Ano  (ex.01/2001):"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   780
         TabIndex        =   43
         Top             =   270
         Width           =   1005
      End
   End
   Begin VB.Frame FraAno 
      Caption         =   "Ano do Relatório:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   3240
      TabIndex        =   38
      Top             =   1680
      Visible         =   0   'False
      Width           =   2565
      Begin MSComCtl2.DTPicker dtpAno 
         Height          =   315
         Left            =   840
         TabIndex        =   10
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy"
         DateIsNull      =   -1  'True
         Format          =   104988675
         CurrentDate     =   37460
      End
   End
   Begin MSAdodcLib.Adodc DatPAlternativo 
      Height          =   330
      Left            =   4380
      Top             =   240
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
      Caption         =   "DatPAlternativo"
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   2640
      Top             =   2760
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2520
      Top             =   3120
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
      Caption         =   "DatPcr"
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
   Begin MSAdodcLib.Adodc DatMoedas 
      Height          =   330
      Left            =   6420
      Top             =   4140
      Visible         =   0   'False
      Width           =   2070
      _ExtentX        =   3651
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
      Caption         =   "DatMoedas"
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
   Begin VB.Frame FraTipoRel 
      Caption         =   "Tipo de Relatório:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   60
      TabIndex        =   37
      Top             =   780
      Width           =   10995
      Begin VB.OptionButton optSinteticoCr 
         Caption         =   "Sintetico por CR"
         Height          =   375
         Left            =   4800
         TabIndex        =   47
         Top             =   330
         Width           =   1455
      End
      Begin VB.OptionButton optAnaliticoCr 
         Caption         =   "Analitico por CR"
         Height          =   195
         Left            =   1680
         TabIndex        =   46
         Top             =   410
         Width           =   1455
      End
      Begin VB.OptionButton optQuadroCr 
         Caption         =   "Quadro Mensal CR"
         Height          =   255
         Left            =   9240
         TabIndex        =   7
         Top             =   375
         Width           =   1665
      End
      Begin VB.OptionButton optAnual 
         Caption         =   "Sintetico Anual"
         Height          =   270
         Left            =   7800
         TabIndex        =   6
         Top             =   375
         Width           =   1605
      End
      Begin VB.OptionButton optMensalSintetico 
         Caption         =   "Sintetico Mensal"
         Height          =   270
         Left            =   3240
         TabIndex        =   4
         Top             =   375
         Width           =   1545
      End
      Begin VB.OptionButton OptMensalAnalitico 
         Caption         =   "Analítico Mensal"
         Height          =   270
         Left            =   120
         TabIndex        =   3
         Top             =   375
         Value           =   -1  'True
         Width           =   1605
      End
      Begin VB.OptionButton optQuadro 
         Caption         =   "Quadro Mensal"
         Height          =   270
         Left            =   6360
         TabIndex        =   5
         Top             =   375
         Width           =   1635
      End
   End
   Begin VB.Frame FraTipoPlano 
      Caption         =   "Tipo de Plano:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   690
      Left            =   60
      TabIndex        =   36
      Top             =   60
      Width           =   10995
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelCustos.frx":2AFA
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         Top             =   255
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "pldi_tx_descricao"
         BoundColumn     =   "pldi_cd_codigo"
         Text            =   ""
      End
      Begin VB.OptionButton OptAlternativo 
         Caption         =   "Plano Alternativo :"
         Height          =   285
         Left            =   2580
         TabIndex        =   1
         Top             =   300
         Width           =   1605
      End
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   600
         TabIndex        =   0
         Top             =   300
         Value           =   -1  'True
         Width           =   1605
      End
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   8880
      Top             =   4080
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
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
      Caption         =   "DatIdentificador"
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
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7410
      TabIndex        =   29
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6060
      TabIndex        =   28
      Top             =   5040
      Width           =   1215
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período (Vencimento/Pagamento):"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   60
      TabIndex        =   39
      Top             =   1680
      Width           =   5700
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1095
         TabIndex        =   8
         Top             =   300
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   104988673
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3330
         TabIndex        =   9
         Top             =   300
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   104988673
         CurrentDate     =   37460
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   495
         TabIndex        =   41
         Top             =   345
         Width           =   540
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2925
         TabIndex        =   40
         Top             =   345
         Width           =   375
      End
   End
   Begin VB.Frame FraEscopo 
      Caption         =   "Escopo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   60
      TabIndex        =   30
      Top             =   2520
      Width           =   10995
      Begin MSAdodcLib.Adodc DatContaPA 
         Height          =   330
         Left            =   4300
         Top             =   960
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
         Caption         =   "DatContaPA"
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
      Begin Threed.SSPanel PanResultado 
         Height          =   420
         Left            =   120
         TabIndex        =   22
         Top             =   1800
         Width           =   5280
         _Version        =   65536
         _ExtentX        =   9313
         _ExtentY        =   741
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkApresentarCR 
            Caption         =   "Apresentar CR"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   2520
            TabIndex        =   48
            Top             =   90
            Width           =   2190
         End
         Begin VB.CheckBox ChkResultado 
            Caption         =   "Apresentar Resultado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   240
            TabIndex        =   23
            Top             =   90
            Width           =   2190
         End
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   930
         Left            =   5520
         TabIndex        =   31
         Top             =   1440
         Width           =   3420
         _Version        =   65536
         _ExtentX        =   6032
         _ExtentY        =   1640
         _StockProps     =   14
         Caption         =   "Valores em:"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkReal 
            Caption         =   "Real"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   105
            TabIndex        =   24
            Top             =   285
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelCustos.frx":2B18
            Height          =   315
            Left            =   960
            TabIndex        =   25
            Top             =   525
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   ""
         End
         Begin VB.Label LblMoeda 
            Caption         =   "Indexador:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   105
            TabIndex        =   32
            Top             =   570
            Width           =   900
         End
      End
      Begin Threed.SSCommand CmdLimpar 
         Height          =   330
         Left            =   10155
         TabIndex        =   14
         Top             =   300
         Width           =   465
         _Version        =   65536
         _ExtentX        =   820
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":2B30
         Picture         =   "FrmRelCustos.frx":2F82
      End
      Begin MSMask.MaskEdBox Mskconta 
         Height          =   330
         Left            =   1440
         TabIndex        =   12
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmRelCustos.frx":3094
         Height          =   330
         Left            =   2325
         TabIndex        =   13
         Top             =   300
         Width           =   7680
         _ExtentX        =   13547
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
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1440
         TabIndex        =   15
         Top             =   675
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelCustos.frx":30AB
         Height          =   330
         Left            =   2325
         TabIndex        =   16
         Top             =   675
         Width           =   7680
         _ExtentX        =   13547
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "cere_cd_estruturado"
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
      Begin Threed.SSCommand CmdLimpar2 
         Height          =   330
         Left            =   10155
         TabIndex        =   17
         Top             =   645
         Width           =   480
         _Version        =   65536
         _ExtentX        =   847
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":30C0
         Picture         =   "FrmRelCustos.frx":3512
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelCustos.frx":3624
         Height          =   315
         Left            =   1425
         TabIndex        =   20
         Top             =   1425
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   4710
         TabIndex        =   21
         Top             =   1425
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelCustos.frx":3643
         Picture         =   "FrmRelCustos.frx":3A95
      End
      Begin Threed.SSCommand CmdExcluirContaPA 
         Height          =   330
         Left            =   10155
         TabIndex        =   19
         Top             =   1020
         Width           =   480
         _Version        =   65536
         _ExtentX        =   847
         _ExtentY        =   582
         _StockProps     =   78
         Enabled         =   0   'False
         MouseIcon       =   "FrmRelCustos.frx":3BA7
         Picture         =   "FrmRelCustos.frx":3FF9
      End
      Begin MSDataListLib.DataCombo CboContaPA 
         Bindings        =   "FrmRelCustos.frx":410B
         Height          =   330
         Left            =   1440
         TabIndex        =   18
         Top             =   1020
         Width           =   8595
         _ExtentX        =   15161
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "itpd_tx_descricao"
         BoundColumn     =   "itpd_cd_estruturado"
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
      Begin VB.Label lblContaPA 
         Caption         =   "Conta Alternativa:"
         Enabled         =   0   'False
         Height          =   255
         Left            =   120
         TabIndex        =   44
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label LblIdentificador2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Identificador:"
         DataField       =   "c"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   105
         TabIndex        =   35
         Top             =   1470
         Width           =   1005
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Contábil:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   34
         Top             =   345
         Width           =   1125
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   33
         Top             =   720
         Width           =   1125
      End
   End
   Begin Threed.SSPanel PanCRInativo 
      Height          =   420
      Left            =   120
      TabIndex        =   45
      Top             =   4995
      Width           =   5160
      _Version        =   65536
      _ExtentX        =   9102
      _ExtentY        =   741
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox ChkImprimirCRInativo 
         Caption         =   "Imprimir CRs Inativos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2520
         TabIndex        =   27
         Top             =   90
         Width           =   2190
      End
      Begin VB.CheckBox ChkImprimirCRAtivo 
         Caption         =   "Imprimir CRs Ativos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   26
         Top             =   90
         Width           =   2190
      End
   End
End
Attribute VB_Name = "FrmRelCustos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Function FunConfiguraCampos()

    'Henrique Lima - 01/04/09 - Configura os campos para o tipo de relatório
    If (optQuadro.Value Or optMensalSintetico.Value Or OptMensalAnalitico.Value Or optAnual.Value Or optSinteticoCr.Value Or optAnaliticoCr.Value) Then
    
        Me.CboPcr.Enabled = True
        Me.CmdLimpar2.Enabled = True
        Me.LblPcr.Enabled = True
        Me.MskPcr.Enabled = True
        OptAlternativo.Enabled = True
        CboPAlternativo.Enabled = True
        
    ElseIf (optQuadroCr.Value) Then
    
        Me.CboPcr.Enabled = False
        Me.CmdLimpar2.Enabled = False
        Me.LblPcr.Enabled = False
        Me.MskPcr.Enabled = False
        OptAlternativo.Enabled = False
        CboPAlternativo.Enabled = False
        
        CmdLimpar2_Click
        
    End If
    
End Function
Private Sub CboPAlternativo_LostFocus()
   'Henrique Lima - 01/04/09 - Evita que a consulta seja efetuada se um Plano Alternativo não for selecionado
   If (CboPAlternativo.Text <> "") Then
     subConectarControleDadosNV DatContaPA, "SELECT (itpd_tx_descricao + ' - ' +  itpd_cd_estruturado) as itpd_tx_descricao, itpd_cd_estruturado FROM ItensPDiversos WHERE pldi_cd_codigo = " & CboPAlternativo.BoundText & " AND itpd_tx_tipo = 'A' ORDER BY itpd_tx_descricao", Estatico
   End If
End Sub


Private Sub CmdExcluirContaPA_Click()
      
    Me.CboContaPA.BoundText = 0
    CboContaPA.Text = ""
  
End Sub


Private Sub MskConta_LostFocus()
  If Mskconta.Text <> "" Then
    CboPlanoContas.BoundText = Mskconta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      Mskconta.SetFocus
    End If
  End If
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    MskPcr.Mask = ""
    MskPcr.Text = ""

    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    MskPcr.Text = CboPcr.BoundText
    'Henrique Lima - 01/04/09 - Aplica a máscara após o valor ser atribuído
    MskPcr.Mask = Left(pPCRmascara, Len(CboPcr.BoundText))
  End If
End Sub

Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPlanoContas.BoundText = Mskconta.Text
      CboPlanoContas.SetFocus
      Exit Sub
    End If
    Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub MskPcr_GotFocus()
    'Henrique Lima - 01/04/09 - No início, a máscara é usada no tamanho máximo.
    MskPcr.Mask = ""
    If (Len(CboPcr.BoundText) <> 0) Then
        MskPcr.Text = CboPcr.BoundText + Space(Len(pPCRmascara) - Len(CboPcr.BoundText))
    End If
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If Trim(MskPcr.Text) <> "" Then
    'Henrique Lima - 01/04/09 - A máscara se adequa ao tamanho do campo
    MskPcr.Mask = Left(pPCRmascara, Len(Trim(MskPcr.Text)) + 1)
    MskPcr.PromptInclude = True
    CboPcr.BoundText = Trim(MskPcr.Text)
    If CboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If MskPcr.Visible = True Then MskPcr.SetFocus
    End If
  Else
    'Henrique Lima - 01/04/09 - Limpa a descrição quando o código é limpo
    CboPcr.BoundText = 0
    CboPcr.Text = ""
  End If
  MskPcr.PromptInclude = True
End Sub

Private Sub OptAlternativo_Click()
    
    CboPAlternativo.Enabled = True
    
    'Plano Contábil
    Me.Mskconta.Enabled = False
    Me.CboPlanoContas.Enabled = False
    Me.CmdLimpar.Enabled = False
    Me.LblConta.Enabled = False
    
    'Henrique Lima - 01/04/09 - Limpa o campo desabilitado
    CmdLimpar_Click
    CmdExcluirContaPA_Click
    
    If OptMensalAnalitico Or Me.optMensalSintetico Or optAnaliticoCr Or optSinteticoCr = True Then
        
        'Plano Alternativo
        Me.CmdExcluirContaPA.Enabled = True
        Me.CboContaPA.Enabled = True
        Me.lblContaPA.Enabled = True
        
    End If
End Sub

Private Sub optAnaliticoCr_Click()
'Daniel coelho - 16/05/2011
  FraPeriodo.Visible = True
  FraAcumulado.Visible = False
  PanCRInativo.Visible = False
  FraAno.Visible = False
  FraPeriodo.Left = (Me.Width - FraPeriodo.Width) / 2
  PanResultado.Visible = True

  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
    
  If Me.OptAlternativo.Value = True Then
        Me.CmdExcluirContaPA.Enabled = True
        Me.CboContaPA.Enabled = True
        Me.lblContaPA.Enabled = True
  End If

  FunConfiguraCampos
End Sub

Private Sub optAnual_Click()
  FraPeriodo.Visible = False
  FraAcumulado.Visible = False
  PanCRInativo.Visible = False
  FraAno.Visible = True
  dtpAno.Value = Now
  PanResultado.Visible = False
  
  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
  'Henrique Lima - 01/04/09 - Configura os Campos
  FunConfiguraCampos
  
End Sub

Private Sub OptContabil_Click()
  
    CboPAlternativo.Text = ""
    CboPAlternativo.Enabled = False
    OptAlternativo.Enabled = True
    
    'Plano Contábil
    Me.Mskconta.Enabled = True
    Me.CboPlanoContas.Enabled = True
    Me.CmdLimpar.Enabled = True
    Me.LblConta.Enabled = True
    
    'Plano Alternativo
    Me.CboContaPA.Text = ""
    Me.CmdExcluirContaPA.Enabled = False
    Me.CboContaPA.Enabled = False
    Me.lblContaPA.Enabled = False
     
End Sub

Private Sub OptMensalAnalitico_Click()
  FraPeriodo.Visible = True
  FraAcumulado.Visible = False
  PanCRInativo.Visible = False
  FraAno.Visible = False
  FraPeriodo.Left = (Me.Width - FraPeriodo.Width) / 2
  PanResultado.Visible = True
    ChkApresentarCR.Enabled = True
    ChkApresentarCR.Value = False
  
  If Me.OptAlternativo.Value = True Then
        Me.CmdExcluirContaPA.Enabled = True
        Me.CboContaPA.Enabled = True
        Me.lblContaPA.Enabled = True
  End If
  'Henrique Lima - 01/04/09 - Configura os Campos
  FunConfiguraCampos

End Sub

Private Sub optMensalSintetico_Click()
  FraPeriodo.Visible = True
  FraAcumulado.Visible = False
  PanCRInativo.Visible = False
  FraAno.Visible = False
  FraPeriodo.Left = (Me.Width - FraPeriodo.Width) / 2
  PanResultado.Visible = True
  
  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
  If Me.OptAlternativo.Value = True Then
        Me.CmdExcluirContaPA.Enabled = True
        Me.CboContaPA.Enabled = True
        Me.lblContaPA.Enabled = True
  End If
  'Henrique Lima - 01/04/09 - Configura os Campos
  FunConfiguraCampos

End Sub

Private Sub OptQuadro_Click()

    FraPeriodo.Visible = True
    FraAcumulado.Visible = True
    PanCRInativo.Visible = False
    dtpAcumulado.Value = Format(Now, "MM/yyyy")
    FraAno.Visible = False
    FraPeriodo.Left = 105
    PanResultado.Visible = True
    Me.CmdExcluirContaPA.Enabled = False
    Me.CboContaPA.Enabled = False
    Me.lblContaPA.Enabled = False
    

  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
    
    'Henrique Lima - 01/04/09 - Configura os Campos
    FunConfiguraCampos
    optQuadro.SetFocus 'workarround Evita que perca o foco

End Sub

Private Sub ChkReal_Click()
  If ChkReal.Value = 0 Then
    CboMoedas.Enabled = True
  Else
    CboMoedas.Enabled = False
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdLimpar_Click()
  CboPlanoContas.BoundText = 0
  CboPlanoContas.Text = ""
  Mskconta.Text = ""
End Sub

Private Sub CmdLimpar2_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""

  MskPcr.Mask = ""
  MskPcr.Text = ""
  'Henrique Lima - 01/04/09 - Aplica máscara padrão
  MskPcr.Mask = pPCRmascara
End Sub

Private Sub CmdLimparIdentif_Click()
  CboIdentificador.BoundText = 0
  CboIdentificador.Text = ""
End Sub

Private Sub Form_Activate()
  Set Formulario = FrmRelCustos
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
  If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamento", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If
 ' subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
  subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
  subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
  
  dtpInicio.Value = funPrimeiroDiaMes(Now)
  dtpFim.Value = funUltimoDiaMes(Now)
  
  OptMensalAnalitico_Click
  dtpAcumulado.Value = Now
  
End Sub

Private Sub CmdImprimir_Click()
  FrmRelCustos.MousePointer = vbHourglass
  
  If CboPAlternativo <> "" Then
    DatPAlternativo.Recordset.bookmark = CboPAlternativo.SelectedItem
  End If
  
  'Verificações
  If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
    MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
    CboPAlternativo.SetFocus
    Me.MousePointer = vbDefault
    Exit Sub
  End If
    
  On Error GoTo Erro
  If OptMensalAnalitico.Value Or optMensalSintetico.Value Then
    funRelMensal
  ElseIf optAnaliticoCr.Value Or optSinteticoCr.Value Then
    funRelMensalCR
  ElseIf optQuadro.Value Then
    funRelQuadro
  ElseIf optQuadroCr.Value Then
    funRelQuadroCr
  ElseIf optAnual.Value Then
    funRelAnual
  End If
  FrmRelCustos.MousePointer = vbDefault
  Exit Sub

Erro:
  MsgBox "Ocorreu o seguinte erro:" & Chr(13) & Err.Number & " - " & Err.Description, vbCritical, "Erro na impressão"
  FrmRelCustos.MousePointer = vbDefault
  Resume Next
End Sub

Private Function funRelMensal() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustos_Mensal"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLT_FiltroPeriodo = "De " & dtpInicio.Value & " até " & dtpFim.Value
  
  'Conta contábil
  If Me.OptContabil.Value = True Then
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
        XLO_COMANDO.Parameters(3).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
        XLO_COMANDO.Parameters(4).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
        XLT_FiltroPContas = "Plano de Contas: " & CboPlanoContas.Text
    Else
        XLO_COMANDO.Parameters(3).Value = "0"
        XLO_COMANDO.Parameters(4).Value = "a"
        XLT_FiltroPContas = "Plano de Contas: Geral"
    End If
  Else
    If Me.CboContaPA.Text <> "" Then
        XLO_COMANDO.Parameters(3).Value = Me.CboContaPA.BoundText
        XLO_COMANDO.Parameters(4).Value = Me.CboContaPA.BoundText
        XLT_FiltroPContas = "Plano Alternativo: " & CboPlanoContas.Text
    Else
        XLO_COMANDO.Parameters(3).Value = "0"
        XLO_COMANDO.Parameters(4).Value = "a"
         XLT_FiltroPContas = "Plano Alternativo: Geral"
    End If
  End If
  

  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    XLO_COMANDO.Parameters(5).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
    XLT_FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado").Value + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(5).Value = ""
    XLT_FiltroCCusto = "Centro de Custo: Geral"
  End If

  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(6).Value = CboIdentificador.Text
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(6).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(7).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(7).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(8).Value = PCodEmpresa

  'Tipo do relatório (analítico / sintético)
  If OptMensalAnalitico.Value Or optAnaliticoCr.Value Then
    XLO_COMANDO.Parameters(9).Value = "A"
    XLT_FiltroTitulo = "Demonstrativo de Custos Analítico Mensal"
  ElseIf optMensalSintetico.Value Or optSinteticoCr.Value Then
    XLO_COMANDO.Parameters(9).Value = "S"
    XLT_FiltroTitulo = "Demonstrativo de Custos Sintético Mensal"
  End If
  
  'Filtro de Plano Contábil
  If OptContabil.Value Then
    XLO_COMANDO.Parameters(10).Value = "PC"
  Else
    XLO_COMANDO.Parameters(10).Value = "PA"
  End If
  
  'Filtro do Plano Alternativo
  If CboPAlternativo.Text <> "" Then
    XLO_COMANDO.Parameters(11).Value = DatPAlternativo.Recordset.Fields("pldi_cd_codigo").Value
  Else
    XLO_COMANDO.Parameters(11).Value = 0
  End If
    
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelMensal = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  If OptMensalAnalitico.Value Then
    If (ChkApresentarCR.Value = 1) Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_Analitico_ExibeCR.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_Analitico.rpt")
    End If
  ElseIf optAnaliticoCr.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_AnaliticoCR.rpt")
  ElseIf optMensalSintetico.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_Sintetico.rpt")
  ElseIf optSinteticoCr.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_SinteticoCR.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Titulo").Text = Chr(34) + XLT_FiltroTitulo + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
     If Me.CboContaPA.Text <> "" Then
        .GetItemByName("FiltroConta").Text = Chr(34) + "Conta Alternativa: " & Me.CboContaPA.Text + Chr(34)
     ElseIf Me.CboPlanoContas.Text <> "" Then
        .GetItemByName("FiltroConta").Text = Chr(34) + "Conta Contábil: " & Me.CboPlanoContas.Text + Chr(34)
     End If
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(10).Value + Chr(34)
    .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(ChkResultado.Value)) + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelMensal = True
End Function


Private Function funRelMensalCR() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustos_MensalCR"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLT_FiltroPeriodo = "De " & dtpInicio.Value & " até " & dtpFim.Value
  
  'Conta contábil
  If Me.OptContabil.Value = True Then
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
        XLO_COMANDO.Parameters(3).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
        XLO_COMANDO.Parameters(4).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
        XLT_FiltroPContas = "Plano de Contas: " & CboPlanoContas.Text
    Else
        XLO_COMANDO.Parameters(3).Value = "0"
        XLO_COMANDO.Parameters(4).Value = "a"
        XLT_FiltroPContas = "Plano de Contas: Geral"
    End If
  Else
    If Me.CboContaPA.Text <> "" Then
        XLO_COMANDO.Parameters(3).Value = Me.CboContaPA.BoundText
        XLO_COMANDO.Parameters(4).Value = Me.CboContaPA.BoundText
        XLT_FiltroPContas = "Plano Alternativo: " & CboPlanoContas.Text
    Else
        XLO_COMANDO.Parameters(3).Value = "0"
        XLO_COMANDO.Parameters(4).Value = "a"
         XLT_FiltroPContas = "Plano Alternativo: Geral"
    End If
  End If
  

  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    XLO_COMANDO.Parameters(5).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
    XLT_FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado").Value + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(5).Value = ""
    XLT_FiltroCCusto = "Centro de Custo: Geral"
  End If

  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(6).Value = CboIdentificador.Text
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(6).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(7).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(7).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(8).Value = PCodEmpresa

  'Tipo do relatório (analítico / sintético)
  If OptMensalAnalitico.Value Or optAnaliticoCr.Value Then
    XLO_COMANDO.Parameters(9).Value = "A"
    XLT_FiltroTitulo = "Demonstrativo de Custos Analítico Mensal"
  ElseIf optMensalSintetico.Value Or optSinteticoCr.Value Then
    XLO_COMANDO.Parameters(9).Value = "S"
    XLT_FiltroTitulo = "Demonstrativo de Custos Sintético Mensal"
  End If
  
  'Filtro de Plano Contábil
  If OptContabil.Value Then
    XLO_COMANDO.Parameters(10).Value = "PC"
  Else
    XLO_COMANDO.Parameters(10).Value = "PA"
  End If
  
  'Filtro do Plano Alternativo
  If CboPAlternativo.Text <> "" Then
    XLO_COMANDO.Parameters(11).Value = DatPAlternativo.Recordset.Fields("pldi_cd_codigo").Value
  Else
    XLO_COMANDO.Parameters(11).Value = 0
  End If
    

 XLO_COMANDO.Parameters(12).Value = PCodEmpresa
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelMensalCR = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  If optAnaliticoCr.Value = True Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_AnaliticoCR.rpt")
  ElseIf optSinteticoCr.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Mensal_SinteticoCR.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  With XGR_RELATORIO.ParameterFields
    .GetItemByName("ExibirResultado").AddCurrentValue (IIf(ChkResultado.Value = 0, False, True))
  End With
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Titulo").Text = Chr(34) + XLT_FiltroTitulo + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
     If Me.CboContaPA.Text <> "" Then
        .GetItemByName("FiltroConta").Text = Chr(34) + "Conta Alternativa: " & Me.CboContaPA.Text + Chr(34)
     ElseIf Me.CboPlanoContas.Text <> "" Then
        .GetItemByName("FiltroConta").Text = Chr(34) + "Conta Contábil: " & Me.CboPlanoContas.Text + Chr(34)
     End If
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(10).Value + Chr(34)
    .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(ChkResultado.Value)) + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelMensalCR = True
End Function

Private Function funRelQuadro() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosQuadro"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLO_COMANDO.Parameters(3).Value = funPrimeiroDiaMes(dtpAcumulado.Value)
  XLO_COMANDO.Parameters(4).Value = funPrimeiroDiaMes(dtpInicio.Value) - 1
  XLT_FiltroPeriodo = "De " & dtpInicio.Value & " até " & dtpFim.Value
  XLT_FILTROACUMULADO = "Acumulado Desde: " & Format(dtpAcumulado.Value, "MM/YYYY")
  
  'Conta contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    XLO_COMANDO.Parameters(5).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLO_COMANDO.Parameters(6).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLT_FiltroPContas = "Plano de Contas: " & CboPlanoContas.Text
  Else
    XLO_COMANDO.Parameters(5).Value = "0"
    XLO_COMANDO.Parameters(6).Value = "a"
    XLT_FiltroPContas = "Plano de Contas: Geral"
  End If

  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    XLO_COMANDO.Parameters(7).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
    XLT_FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado").Value + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(7).Value = ""
    XLT_FiltroCCusto = "Centro de Custo: Geral"
  End If

  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(8).Value = CboIdentificador.Text
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(8).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(9).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(9).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(10).Value = PCodEmpresa

  'Filtro de Plano Contábil
  If OptContabil.Value Then
    XLO_COMANDO.Parameters(11).Value = "PC"
  Else
    XLO_COMANDO.Parameters(11).Value = "PA"
  End If
  
  'Filtro do Plano Alternativo
  If CboPAlternativo.Text <> "" Then
    XLO_COMANDO.Parameters(12).Value = DatPAlternativo.Recordset.Fields("pldi_cd_codigo").Value
  Else
    XLO_COMANDO.Parameters(12).Value = 0
  End If
    
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelQuadro = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Quadro.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + XLT_FILTROACUMULADO + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(11).Value + Chr(34)
    .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(ChkResultado.Value)) + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelQuadro = True
End Function

Private Function funRelQuadroCr() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String, _
    XLT_FiltroStatusCR As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosQuadroCR"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLO_COMANDO.Parameters(3).Value = funPrimeiroDiaMes(dtpAcumulado.Value)
  XLO_COMANDO.Parameters(4).Value = funPrimeiroDiaMes(dtpFim.Value) - 1
  XLT_FiltroPeriodo = "De " & dtpInicio.Value & " até " & dtpFim.Value
  XLT_FILTROACUMULADO = "Acumulado Desde: " & Format(dtpAcumulado.Value, "MM/YYYY")

  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = CboIdentificador.Text
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(5).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(6).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(6).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(7).Value = PCodEmpresa
  
  'Conta contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    XLO_COMANDO.Parameters(8).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLO_COMANDO.Parameters(9).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLT_FiltroPContas = "Plano de Contas: " & CboPlanoContas.Text
  Else
    XLO_COMANDO.Parameters(8).Value = ""
    XLO_COMANDO.Parameters(9).Value = ""
    XLT_FiltroPContas = "Plano de Contas: Geral"
  End If

'Início - Larissa 11/07/2008
  'Status do Centro de resultado
  If ChkImprimirCRAtivo.Value = 1 Then
    XLO_COMANDO.Parameters(10).Value = "A"
    If ChkImprimirCRInativo.Value = 1 Then
        XLO_COMANDO.Parameters(11).Value = "I"
        XLT_FiltroStatusCR = "Status CR: Geral"
    Else
        XLO_COMANDO.Parameters(11).Value = "A"
        XLT_FiltroStatusCR = "Status CR: Ativo"
    End If
  Else
    XLO_COMANDO.Parameters(10).Value = "I"
    If ChkImprimirCRInativo.Value = 1 Then
        XLO_COMANDO.Parameters(11).Value = "I"
        XLT_FiltroStatusCR = "Status CR: Inativo"
    Else 'Se o usuário não selecionou nenhum status, o relatório imprime os CRs ativos e inativos
        XLO_COMANDO.Parameters(10).Value = "A"
        XLO_COMANDO.Parameters(11).Value = "I"
        XLT_FiltroStatusCR = "Status CR: Geral"
    End If
  End If
'Fim - Larissa 11/07/2008

  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelQuadroCr = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_QuadroCR.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroAcumulado").Text = Chr(34) + XLT_FILTROACUMULADO + Chr(34)
    .GetItemByName("FiltroConta").Text = Chr(34) + XLT_FiltroPContas + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroStatusCR").Text = Chr(34) + XLT_FiltroStatusCR + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FResultado").Text = Chr(34) + Trim(Str(ChkResultado.Value)) + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelQuadroCr = True
End Function

Private Function funRelAnual() As Boolean
  Dim XLT_FiltroPeriodo As String, _
    XLT_FiltroMoeda As String, _
    XLT_FiltroCCusto  As String, _
    XLT_FiltroTitulo As String, _
    XLT_FiltroIdentificador As String, _
    XLT_FiltroPContas As String, _
    XLT_FILTROACUMULADO As String
  Dim XLO_COMANDO As New ADODB.Command        'Comando para stored procedure
  
  With XLO_COMANDO
    .CommandText = "sp_ORCRelCustosAnual"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'Filtro da data
  XLO_COMANDO.Parameters(1).Value = Year(dtpAno.Value)
  XLT_FiltroPeriodo = "Período: " & Year(dtpAno.Value)
  
  'Conta contábil
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    XLO_COMANDO.Parameters(2).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLO_COMANDO.Parameters(3).Value = DatConta.Recordset.Fields("plco_cd_estruturado").Value
    XLT_FiltroPContas = "Plano de Contas: " & CboPlanoContas.Text
  Else
    XLO_COMANDO.Parameters(2).Value = "0"
    XLO_COMANDO.Parameters(3).Value = "a"
    XLT_FiltroPContas = "Plano de Contas: Geral"
  End If

  'Centro Custos
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
    XLO_COMANDO.Parameters(4).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
    XLT_FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado").Value + _
      " - " + DatPcr.Recordset.Fields("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(4).Value = ""
    XLT_FiltroCCusto = "Centro de Custo: Geral"
  End If

  'Identificador
  If CboIdentificador.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = CboIdentificador.Text
    XLT_FiltroIdentificador = "Identificador: " + CboIdentificador.Text
  Else
    XLO_COMANDO.Parameters(5).Value = ""
    XLT_FiltroIdentificador = "Identificador: Geral"
  End If

  'Moeda
  If CboMoedas.Text <> "" Then
    XLO_COMANDO.Parameters(6).Value = CboMoedas.BoundText
    XLT_FiltroMoeda = "Moeda: " + CboMoedas.Text
  Else
    XLO_COMANDO.Parameters(6).Value = 0
    XLT_FiltroMoeda = "Moeda: Real"
  End If

  'Codigo da empresa
  XLO_COMANDO.Parameters(7).Value = PCodEmpresa

  'Filtro de Plano Contábil
  If OptContabil.Value Then
    XLO_COMANDO.Parameters(8).Value = "PC"
  Else
    XLO_COMANDO.Parameters(8).Value = "PA"
  End If
  
  'Filtro do Plano Alternativo
  If CboPAlternativo.Text <> "" Then
    XLO_COMANDO.Parameters(9).Value = DatPAlternativo.Recordset.Fields("pldi_cd_codigo").Value
  Else
    XLO_COMANDO.Parameters(9).Value = 0
  End If

  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    funRelAnual = False
    Exit Function
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemCustos_Anual.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("FiltroPeriodo").Text = Chr(34) + XLT_FiltroPeriodo + Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) + XLT_FiltroCCusto + Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + XLT_FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroMoeda").Text = Chr(34) + XLT_FiltroMoeda + Chr(34)
    .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FTipo").Text = Chr(34) + XLO_COMANDO.Parameters(8).Value + Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
  funRelAnual = True
End Function

Private Sub optQuadroCr_Click()

    FraAcumulado.Visible = True
    PanCRInativo.Visible = True
    FraAno.Visible = False
    FraPeriodo.Visible = True
    FraPeriodo.Left = 120
    
  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
    
    ChkImprimirCRAtivo.Value = 1
    ChkImprimirCRInativo.Value = 1
    
    'Henrique Lima - 01/04/09 - Configura os campos
    FunConfiguraCampos
    optQuadroCr.SetFocus 'workarround Evita que perca o foco
    
End Sub

Private Sub SSCommand1_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  Dim XLT_MASCARA As String
  XLT_MASCARA = MskPcr.Mask
  MskPcr.Mask = ""
  MskPcr.Text = ""
  MskPcr.Mask = XLT_MASCARA
End Sub

Private Sub optSinteticoCr_Click()
  ' Daniel Coelho - 16/05/2011
  FraPeriodo.Visible = True
  FraAcumulado.Visible = False
  PanCRInativo.Visible = False
  FraAno.Visible = False
  FraPeriodo.Left = (Me.Width - FraPeriodo.Width) / 2
  PanResultado.Visible = True

  ChkApresentarCR.Enabled = False
    ChkApresentarCR.Value = False
  
  If Me.OptAlternativo.Value = True Then
        Me.CmdExcluirContaPA.Enabled = True
        Me.CboContaPA.Enabled = True
        Me.lblContaPA.Enabled = True
  End If
  
  FunConfiguraCampos
End Sub
