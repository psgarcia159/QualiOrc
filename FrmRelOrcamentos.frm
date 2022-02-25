VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelOrcamento 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Demonstrativo de Orçamentos"
   ClientHeight    =   4320
   ClientLeft      =   1515
   ClientTop       =   2865
   ClientWidth     =   8820
   Icon            =   "FrmRelOrcamentos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   8820
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   5940
      Top             =   2700
      Visible         =   0   'False
      Width           =   1890
      _ExtentX        =   3334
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
      Left            =   5880
      Top             =   1620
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
   Begin MSAdodcLib.Adodc DatRevisao 
      Height          =   330
      Left            =   4260
      Top             =   3180
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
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
      Caption         =   "DatRevisao"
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
   Begin MSAdodcLib.Adodc DatPAlternativo 
      Height          =   330
      Left            =   5820
      Top             =   300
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
      Left            =   135
      TabIndex        =   34
      Top             =   90
      Width           =   8535
      Begin MSDataListLib.DataCombo CboPAlternativo 
         Bindings        =   "FrmRelOrcamentos.frx":2AFA
         Height          =   315
         Left            =   4320
         TabIndex        =   5
         Top             =   255
         Width           =   4095
         _ExtentX        =   7223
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
         Left            =   2655
         TabIndex        =   4
         Top             =   285
         Width           =   1605
      End
      Begin VB.OptionButton OptContabil 
         Caption         =   "Plano Contábil"
         Height          =   285
         Left            =   765
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   1965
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
      Height          =   1305
      Left            =   135
      TabIndex        =   28
      Top             =   2400
      Width           =   8550
      Begin VB.CheckBox ChkUltRevisao 
         Caption         =   "Última"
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
         Left            =   1260
         TabIndex        =   20
         Top             =   840
         Value           =   1  'Checked
         Width           =   780
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1200
         TabIndex        =   17
         Top             =   315
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelOrcamentos.frx":2B18
         Height          =   330
         Left            =   2085
         TabIndex        =   18
         Top             =   315
         Width           =   6000
         _ExtentX        =   10583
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
         Left            =   8100
         TabIndex        =   19
         Top             =   315
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelOrcamentos.frx":2B2D
         Picture         =   "FrmRelOrcamentos.frx":2F7F
      End
      Begin MSDataListLib.DataCombo CboRevisao 
         Bindings        =   "FrmRelOrcamentos.frx":3091
         Height          =   315
         Left            =   2085
         TabIndex        =   21
         Top             =   810
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DescCombo"
         BoundColumn     =   "orca_nr_Revisao"
         Text            =   ""
      End
      Begin VB.Label LblRevisao 
         Alignment       =   1  'Right Justify
         Caption         =   "Revisão:"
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
         Left            =   90
         TabIndex        =   32
         Top             =   870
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
         Left            =   75
         TabIndex        =   29
         Top             =   360
         Width           =   1125
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7440
      TabIndex        =   23
      Top             =   3825
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Height          =   1470
      Left            =   135
      TabIndex        =   24
      Top             =   825
      Width           =   8550
      _Version        =   65536
      _ExtentX        =   15081
      _ExtentY        =   2593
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
         Height          =   1290
         Left            =   120
         TabIndex        =   33
         Top             =   60
         Width           =   1935
         Begin VB.OptionButton OptPeriodo 
            Caption         =   "Período"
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
            Left            =   480
            TabIndex        =   8
            Top             =   855
            Width           =   975
         End
         Begin VB.OptionButton OptMensal 
            Caption         =   "Mensal"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   480
            TabIndex        =   6
            Top             =   265
            Value           =   -1  'True
            Width           =   810
         End
         Begin VB.OptionButton OptSinteticoAnual 
            Caption         =   "Anual"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   480
            TabIndex        =   7
            Top             =   560
            Width           =   810
         End
      End
      Begin Threed.SSFrame FraMoeda 
         Height          =   1290
         Left            =   5040
         TabIndex        =   30
         Top             =   75
         Width           =   3390
         _Version        =   65536
         _ExtentX        =   5980
         _ExtentY        =   2275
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
            Left            =   1080
            TabIndex        =   15
            Top             =   300
            Value           =   1  'Checked
            Width           =   615
         End
         Begin MSDataListLib.DataCombo CboMoedas 
            Bindings        =   "FrmRelOrcamentos.frx":30AA
            Height          =   315
            Left            =   1080
            TabIndex        =   16
            Top             =   720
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
            Alignment       =   1  'Right Justify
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
            Left            =   120
            TabIndex        =   31
            Top             =   780
            Width           =   900
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1305
         Left            =   2265
         TabIndex        =   25
         Top             =   60
         Width           =   2535
         Begin VB.Frame FraPeriodoFinal 
            Caption         =   "Período Final:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   665
            Left            =   0
            TabIndex        =   0
            Top             =   645
            Width           =   2535
            Begin MSMask.MaskEdBox mskMesFinal 
               Height          =   330
               Left            =   720
               TabIndex        =   12
               Top             =   240
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   2
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "99"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox mskAnoFinal 
               Height          =   330
               Left            =   1660
               TabIndex        =   14
               Top             =   240
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   4
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin VB.Label LblMesFinal 
               Caption         =   "Mês:"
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
               Left            =   310
               TabIndex        =   37
               Top             =   300
               Width           =   375
            End
            Begin VB.Label LblAnoFinal 
               Caption         =   "Ano:"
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
               Left            =   1260
               TabIndex        =   35
               Top             =   300
               Width           =   375
            End
         End
         Begin VB.Frame FraPeriodoInicial 
            Caption         =   "Período Inicial:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   665
            Left            =   0
            TabIndex        =   36
            Top             =   0
            Width           =   2535
            Begin MSMask.MaskEdBox mskMesInicial 
               Height          =   330
               Left            =   720
               TabIndex        =   9
               Top             =   240
               Width           =   450
               _ExtentX        =   794
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   2
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "99"
               PromptChar      =   " "
            End
            Begin MSMask.MaskEdBox mskAnoInicial 
               Height          =   330
               Left            =   1660
               TabIndex        =   10
               Top             =   240
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   4
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Tahoma"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "9999"
               PromptChar      =   " "
            End
            Begin VB.Label LblMesInicial 
               Caption         =   "Mês:"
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
               Left            =   310
               TabIndex        =   2
               Top             =   280
               Width           =   375
            End
            Begin VB.Label LblAnoInicial 
               Caption         =   "Ano:"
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
               Left            =   1260
               TabIndex        =   1
               Top             =   280
               Width           =   375
            End
         End
         Begin MSMask.MaskEdBox MskAno 
            Height          =   330
            Left            =   1665
            TabIndex        =   13
            Top             =   510
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "9999"
            PromptChar      =   " "
         End
         Begin MSMask.MaskEdBox MskMes 
            Height          =   330
            Left            =   720
            TabIndex        =   11
            Top             =   510
            Width           =   450
            _ExtentX        =   794
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   2
            Mask            =   "99"
            PromptChar      =   " "
         End
         Begin VB.Label LblAno 
            Alignment       =   1  'Right Justify
            Caption         =   "Ano:"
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
            Left            =   1230
            TabIndex        =   27
            Top             =   555
            Width           =   375
         End
         Begin VB.Label LblMes 
            Alignment       =   1  'Right Justify
            Caption         =   "Mês:"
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
            Left            =   120
            TabIndex        =   26
            Top             =   555
            Width           =   540
         End
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6075
      TabIndex        =   22
      Top             =   3825
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelOrcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLO_RS As ADODB.Recordset
Dim XLT_CONDICAOREVISAO As String



Private Sub subPegaRevisao()
    Dim XLT_CONDICAO As String
    Dim XLT_SQL As String
    
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        'XLT_CONDICAO = "WHERE cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
        XLT_CONDICAOREVISAO = "WHERE cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
        'Henrique Lima - 31/03 - Filtra por período
        If Me.OptMensal Then
            If Trim(MskMes.Text) <> "" Then
                XLT_CONDICAOREVISAO = XLT_CONDICAOREVISAO & " AND orca_nr_mes = " & MskMes.Text
            End If
            XLT_CONDICAOREVISAO = XLT_CONDICAOREVISAO & " AND orca_nr_ano = " & MskAno.Text
        ElseIf OptSinteticoAnual.Value = True Then
            XLT_CONDICAOREVISAO = XLT_CONDICAOREVISAO & " AND orca_nr_ano = " & MskAno.Text
        ElseIf OptPeriodo.Value = True Then
            XLT_CONDICAOREVISAO = XLT_CONDICAOREVISAO & " AND ( ( orca_nr_ano = " & mskAnoInicial.Text & " AND orca_nr_mes >= " & mskMesInicial.Text & ") OR ( orca_nr_ano = " & mskAnoFinal.Text & " AND orca_nr_mes <=  " & mskMesFinal.Text & " )) "
        End If
       If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            ChkUltRevisao.Value = 1
            CboRevisao.Enabled = False
        Else
            CboRevisao.Enabled = True
        End If
    Else
        CboRevisao.BoundText = ""
        CboRevisao.Text = ""
    End If
    MskPcr.PromptInclude = False
End Sub

Private Sub CboPcr_LostFocus()
  MskPcr_LostFocus
End Sub



Private Sub ChkReal_Click()
  If ChkReal.Value = 0 Then
    CboMoedas.Enabled = True
  Else
    CboMoedas.Enabled = False
    'Henrique Lima - 26/03/09 - O campo deve ser limpo pois verificações são efetuadas
    CboMoedas.Text = ""
    'Henrique Lima
  End If
End Sub

Private Sub ChkUltRevisao_Click()
    If ChkUltRevisao.Value = 0 Then
        CboRevisao.Enabled = True
    Else
        CboRevisao.Enabled = False
    End If
End Sub


Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo, FiltroMoeda, FiltroCCusto  As String
  Dim XLO_SUBRELATORIO As ADODB.Recordset
  Dim XLB_TEMVALOR As Boolean
  
  Dim XLT_SQL                 As String   'SQL usado no relatório
  Dim XLT_CONDICAOPC          As String   'Condição da tabela de Plano de Contas
  Dim XLT_CONDICAOORC         As String   'Condição da tabela de orçamento
  Dim XLT_CONSULTA            As String   'Consulta a ser usada
  Dim XLT_CONDICAOORCano(12)  As String   'Condição para cada mês da tabela anual
  Dim XLI_X                   As Integer
  Dim XLI_COUNT               As Integer  'Contador
  Dim XLT_MESES(12)           As String   'Contém a ordem de exibição dos meses
  Dim XLI_ULTIMONIVEL         As Integer
  Dim XLI_CODIGOPLANO         As Integer
  Dim XLT_CONDICAO As String
  Dim XLT_SQLRELATORIO As String          'SQL Para checagem do relatório
  
  
  'Henrique Lima - 31/03/09 - Verifica se o intervalo de datas está correto
  If FunValidaData Then
      FrmRelOrcamento.MousePointer = vbHourglass
      
      'Relatorio utilizando indexador
      'If CboMoedas.Text <> "" Then SubUtilizarIndexador (FiltroMoeda)
      
      'Verificações
      If OptAlternativo.Value And (CboPAlternativo.Text = "") Then
        MsgBox "Você deve escolher um Plano Alternativo.", vbCritical, "ATENÇÃO"
        CboPAlternativo.SetFocus
        FrmRelOrcamento.MousePointer = vbDefault
        Exit Sub
      End If
      If Trim(MskAno.Text) = "" Then
        MsgBox "O Ano é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
        MskAno.SetFocus
        FrmRelOrcamento.MousePointer = vbDefault
        Exit Sub
      End If
      If ChkReal.Value = False And CboMoedas.BoundText = "" Then
        MsgBox "O Indexador é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
        CboMoedas.SetFocus
        FrmRelOrcamento.MousePointer = vbDefault
        Exit Sub
      End If
      If ChkUltRevisao.Value = False And CboRevisao.BoundText = "" Then
        MsgBox "A definição da Revisão é obrigatório!", vbCritical + vbOKOnly, "ATENÇÃO"
        CboRevisao.SetFocus
        FrmRelOrcamento.MousePointer = vbDefault
        Exit Sub
      End If
      
      'If DatRevisao.Recordset.EOF Then
           ' MsgBox "Não existe orçamento cadastrado para este Centro de Custo no mês especificado.", vbCritical + vbOKOnly, "ATENÇÃO"
           ' FrmRelOrcamento.MousePointer = vbDefault
         ' Exit Sub
     ' End If
  
      
        XLT_SQLRELATORIO = "SELECT * FROM ConsORCComboRevisao " & XLT_CONDICAOREVISAO
        XLT_SQLRELATORIO = XLT_SQLRELATORIO & " ORDER BY orca_nr_ano, orca_nr_mes, orca_nr_revisao DESC"
        subConectarControleDadosNV DatRevisao, XLT_SQLRELATORIO, Estatico
        If DatRevisao.Recordset.EOF Then
            MsgBox "Não existe orçamento cadastrado para este Centro de Custo no mês especificado.", vbCritical + vbOKOnly, "ATENÇÃO"
            'MskPcr.Text = ""
            'CboPcr.Text = ""
            If MskPcr.Visible = True Then CboPcr.SetFocus
            CboRevisao.BoundText = ""
            CboRevisao.Text = ""
            FrmRelOrcamento.MousePointer = vbDefault
            Exit Sub
        Else
            CboRevisao.BoundText = DatRevisao.Recordset.Fields("orca_dt_revisao")
            CboRevisao.Text = DatRevisao.Recordset.Fields("DescCombo")
        End If
      
      'Pegar o SQL básico de acordo com a moeda e plano de contas
      If ChkReal.Value And OptContabil.Value Then
          XLT_CONSULTA = "ConsORCOrcamentoPC"
      ElseIf (Not ChkReal.Value) And OptContabil.Value Then
          XLT_CONSULTA = "ConsORCOrcamentoPCM"
      ElseIf (ChkReal.Value) And OptAlternativo.Value Then
          XLT_CONSULTA = "ConsORCOrcamentoPA"
      ElseIf (Not ChkReal.Value) And OptAlternativo.Value Then
          XLT_CONSULTA = "ConsORCOrcamentoPAM"
      End If
      XLT_SQL = ""
      If OptContabil.Value Then
        XLT_CONDICAOPC = "PlanoContas.empr_cd_empresa =" & CStr(PCodEmpresa)
      Else
        XLT_CONDICAOPC = "empr_cd_empresa =" & CStr(PCodEmpresa)
      End If
      XLT_CONDICAOORC = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
      For XLI_X = 1 To 12
          XLT_CONDICAOORCano(XLI_X) = XLT_CONSULTA & ".empr_cd_empresa =" & CStr(PCodEmpresa)
      Next
            
      'Período
      If Trim(MskMes.Text) <> "" And OptMensal.Value = True Then
          XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_mes = " & MskMes.Text
          FiltroPeriodo = "Período: " & Trim(MskMes.Text) & "/" & Trim(MskAno.Text)
      ElseIf (OptPeriodo.Value = True) Then
      'Henrique Lima - 26/03/09 - Exibe o período no relatório
          FiltroPeriodo = "Período: " & Trim(mskMesInicial.Text) & "/" & Trim(mskAnoInicial.Text) & _
          " a " & Trim(mskMesFinal.Text) & "/" & Trim(mskAnoFinal.Text)
      ElseIf (OptSinteticoAnual.Value = True) Then
          FiltroPeriodo = "Período: " & Trim(MskAno.Text)
      End If
      XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
      'Henrique Lima - 26/03/09 - Filtra por Período
      If OptPeriodo.Value = True Then
          For XLI_X = 1 To 12
            If XLI_X >= mskMesInicial.Text Then
                XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                 " AND " & XLT_CONSULTA & ".orca_nr_mes = " & CStr(XLI_X) & _
                 " AND " & XLT_CONSULTA & ".orca_nr_ano = " & mskAnoInicial.Text
            Else
                XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                 " AND " & XLT_CONSULTA & ".orca_nr_mes = " & CStr(XLI_X) & _
                 " AND " & XLT_CONSULTA & ".orca_nr_ano = " & mskAnoFinal.Text
            End If
          Next
      'Henrique Lima - 30/03/09 - Filtro Anual
      ElseIf OptSinteticoAnual.Value = True Then
        For XLI_X = 1 To 12
             XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_mes = " & CStr(XLI_X) & _
             " AND " & XLT_CONSULTA & ".orca_nr_ano = " & MskAno.Text
        Next
      End If
      
      If OptContabil.Value = False Then
      XLI_CODIGOPLANO = CboPAlternativo.BoundText
      'SubQOpenRecordset ResExiste, "SELECT count(*)FROM RelacaoPlanos INNER JOIN PlanoContas ON PlanoContas.plco_cd_conta = RelacaoPlanos.plco_cd_conta WHERE RelacaoPlanos.itpd_cd_item = " & Str(xItem) & " and PlanoContas.plco_tx_Orcamento = 'S'", Estatico
      XLT_SQL = "SELECT MAX(itpd_cd_ultnivel) AS ULTIMONIVEL FROM ItensPDiversos where pldi_cd_codigo = " & XLI_CODIGOPLANO & ", Estatico"
      End If
      'Centro Custos
      If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    '    XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
    '    FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
    '      " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    '    For XLI_X = 1 To 12
    '        XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
    '               " AND " & XLT_CONSULTA & ".cere_cd_PCR = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
    '    Next
        XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
        FiltroCCusto = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
          " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
        For XLI_X = 1 To 12
            XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                   " AND " & XLT_CONSULTA & ".cere_cd_EstrutSM LIKE '" & DatPcr.Recordset.Fields("cere_cd_EstrutSM") & "%'"
        Next
      Else
        FiltroCCusto = "Centro de Custo: Geral"
      End If
                    
      'Moeda
      If CboMoedas.Text <> "" Then
        XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
        FiltroMoeda = "Moeda: " + CboMoedas.Text
        For XLI_X = 1 To 12
            XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                   " AND " & XLT_CONSULTA & ".moed_cd_CodMoeda = " & CboMoedas.BoundText
        Next
      Else
        FiltroMoeda = "Moeda: Real"
      End If
      
      'Revisão
      If ChkUltRevisao Then
        XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
        For XLI_X = 1 To 12
            XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                   " AND " & XLT_CONSULTA & ".orca_tx_UltRevisao = 'S'"
        Next
      ElseIf CboRevisao.Text <> "" Then
        XLT_CONDICAOORC = XLT_CONDICAOORC & " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
        For XLI_X = 1 To 12
            XLT_CONDICAOORCano(XLI_X) = XLT_CONDICAOORCano(XLI_X) & _
                   " AND " & XLT_CONSULTA & ".orca_nr_Revisao = " & CboRevisao.BoundText
        Next
      End If
      If (OptContabil.Value And OptPeriodo.Value) Then
          XLT_SQL = _
                "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa," & _
                "plco_cd_EstrutSM, plco_tx_tipo, natu_cd_natureza, plco_tx_classificacao, "
    
          If CSng(mskMesInicial.Text) <= CSng(mskMesFinal.Text) Then
               XLI_COUNT = 1
               For XLI_X = CSng(mskMesInicial.Text) To CSng(mskMesFinal.Text)
                  If XLI_X = 12 And XLI_COUNT = 12 Then
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                      " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                      "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                      
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ""
                  Else
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                      " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                      "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                      
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                  End If
                  Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                  XLI_COUNT = XLI_COUNT + 1
               Next
               For XLI_X = XLI_COUNT To 12
                  If XLI_X = 12 Then
                      XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                  Else
                      XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                  End If
               Next
          Else
               XLI_COUNT = 1
               For XLI_X = CSng(mskMesInicial.Text) To 12
                   XLT_SQL = XLT_SQL & _
                   "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                   " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                   "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                   
                   XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                          
                  Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select

                   XLI_COUNT = XLI_COUNT + 1
               Next
               For XLI_X = 1 To CSng(mskMesFinal.Text)
                  If XLI_COUNT = 12 Then
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                      " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                      "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                      
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                  Else
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                      " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                      "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                      
                      XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                  End If
                  Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                  End Select
                  
                  XLI_COUNT = XLI_COUNT + 1
               Next
               For XLI_X = XLI_COUNT To 12
                  If XLI_X = 12 Then
                      XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                  Else
                      XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                  End If
               Next
          End If

          XLT_SQL = XLT_SQL & _
                "FROM  PlanoContas " & _
                "WHERE (" & XLT_CONDICAOPC & ") " & _
                "ORDER BY plco_cd_estruturado "
    
          FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Por Período"
          
      ElseIf OptContabil.Value And OptSinteticoAnual.Value Then
            XLT_SQL = _
                "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, natu_cd_natureza, plco_tx_classificacao, "
                
            For XLI_X = 1 To CInt(MskMes.Text)
               If XLI_X = 12 Then
                  XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_X)) & ", "
                          
                  XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
              Else
                  XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS VALOR" & Trim(Str(XLI_X)) & ", "
                 
                  XLT_SQL = XLT_SQL & _
                      "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                          " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                          "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
              End If
            Next
            
            For XLI_X = CInt(MskMes.Text) + 1 To 12
               If XLI_X = 12 Then
                  XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
               Else
                  XLT_SQL = XLT_SQL & _
                      "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
               End If
            Next
      
            XLT_SQL = XLT_SQL & _
                "FROM  PlanoContas " & _
                "WHERE (" & XLT_CONDICAOPC & ") " & _
                "ORDER BY plco_cd_estruturado "
    
            FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual"
      ElseIf OptContabil.Value And OptMensal.Value Then
        'SQL para relatório mensal plano de contas
        XLT_SQL = _
          "SELECT  plco_cd_Estruturado, plco_cd_UltNivel, plco_tx_DescContabil, empr_cd_Empresa, plco_cd_EstrutSM, plco_tx_tipo, natu_cd_natureza, plco_tx_classificacao, " & _
             "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                 " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                 "(" & XLT_CONDICAOORC & ")) AS VALOR " & _
          "FROM  PlanoContas " & _
          "WHERE (" & XLT_CONDICAOPC & ") " & _
          "ORDER BY plco_cd_estruturado "
        FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Mensal"
      ElseIf (OptAlternativo.Value And OptPeriodo.Value) Then
        'SQL para relatório por Período do Plano Alternativo

          XLT_SQL = _
              "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
                     "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
                     "itpd_tx_descricao AS plco_tx_DescContabil, " & _
                     "PlanosDiversos.empr_cd_empresa, " & _
                     "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
                     "itpd_tx_tipo AS plco_tx_Tipo, " & _
                     "ItensPDiversos.natu_cd_natureza, " & _
                     "itpd_tx_classificacao as plco_tx_classificacao, "
          If (ChkReal.Value) Then
              If CSng(mskMesInicial.Text) <= CSng(mskMesFinal.Text) Then
                XLI_COUNT = 1
                For XLI_X = CSng(mskMesInicial.Text) To CSng(mskMesFinal.Text)
                        If XLI_X = 12 And XLI_COUNT = 12 Then
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                        Else
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        End If
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = XLI_COUNT To 12
                    If XLI_X = 12 Then
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                    Else
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                    End If
                Next
              Else
                XLI_COUNT = 1
                For XLI_X = CSng(mskMesInicial.Text) To 12
                        XLT_SQL = XLT_SQL & _
                        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                        "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                        
                        XLT_SQL = XLT_SQL & _
                        "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                        " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                        "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                        
                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = 1 To CSng(mskMesFinal.Text)
                        If XLI_COUNT = 12 Then
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                        Else
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        End If
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                       
                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = XLI_COUNT To 12
                    If XLI_X = 12 Then
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                    Else
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                    End If
                Next
              End If
          Else
              If CSng(mskMesInicial.Text) <= CSng(mskMesFinal.Text) Then
                XLI_COUNT = 1
                For XLI_X = CSng(mskMesInicial.Text) To CSng(mskMesFinal.Text)
                        If XLI_X = 12 And XLI_COUNT = 12 Then
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                        Else
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        End If
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                        
                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = XLI_COUNT To 12
                    If XLI_X = 12 Then
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                    Else
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                    End If
                Next
              Else
                XLI_COUNT = 1
                For XLI_X = CSng(mskMesInicial.Text) To 12
                        XLT_SQL = XLT_SQL & _
                        "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                        " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                        "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                        
                        XLT_SQL = XLT_SQL & _
                        "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                        " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                        "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select
                        
                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = 1 To CSng(mskMesFinal.Text)
                        If XLI_COUNT = 12 Then
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                        Else
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_COUNT)) & ", "
                            
                            XLT_SQL = XLT_SQL & _
                            "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                            " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                            "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                        End If
                        Select Case XLI_X
                            Case 1
                                XLT_MESES(XLI_COUNT) = "JAN."
                            Case 2
                                XLT_MESES(XLI_COUNT) = "FEV."
                            Case 3
                                XLT_MESES(XLI_COUNT) = "MAR."
                            Case 4
                                XLT_MESES(XLI_COUNT) = "ABR."
                            Case 5
                                XLT_MESES(XLI_COUNT) = "MAI."
                            Case 6
                                XLT_MESES(XLI_COUNT) = "JUN."
                            Case 7
                                XLT_MESES(XLI_COUNT) = "JUL."
                            Case 8
                                XLT_MESES(XLI_COUNT) = "AGO."
                            Case 9
                                XLT_MESES(XLI_COUNT) = "SET."
                            Case 10
                                XLT_MESES(XLI_COUNT) = "OUT."
                            Case 11
                                XLT_MESES(XLI_COUNT) = "NOV."
                            Case 12
                                XLT_MESES(XLI_COUNT) = "DEZ."
                        End Select

                        XLI_COUNT = XLI_COUNT + 1
                Next
                For XLI_X = XLI_COUNT To 12
                    If XLI_X = 12 Then
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                    Else
                        XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                    End If
                Next
              End If
          End If
          XLT_SQL = XLT_SQL & _
                "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
                "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
                "WHERE (" & XLT_CONDICAOPC & ") " & _
                "AND ItensPDiversos.pldi_cd_codigo = " & CboPAlternativo.BoundText & " " & _
                "ORDER BY itpd_cd_estruturado "
          FrmVisRelatorios.Caption = "Demonstrativo de Orçamento por Período - Plano Alternativo"
      ElseIf (OptAlternativo.Value And OptSinteticoAnual.Value) Then
              XLT_SQL = _
                  "SELECT DISTINCT itpd_cd_estruturado AS plco_cd_estruturado, " & _
                         "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
                         "itpd_tx_descricao AS plco_tx_DescContabil, " & _
                         "PlanosDiversos.empr_cd_empresa, " & _
                         "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
                         "itpd_tx_tipo AS plco_tx_Tipo, " & _
                         "ItensPDiversos.natu_cd_natureza, " & _
                         "itpd_tx_classificacao as plco_tx_classificacao, "
              'Henrique Lima - 26/03/09 - As colunas natu_cd_natureza e plco_tx_classificacao foram adicionadas
              'Henrique Lima - 26/03/09 - Se a moeda for o Real A tabela deve ser a "ConsORCOrcamentoPA"
              If (ChkReal.Value) Then
                    For XLI_X = 1 To CInt(MskMes.Text)
                      If XLI_X = 12 Then
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
                              
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                      Else
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPA.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
                              
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                      End If
                    Next
              Else
                    For XLI_X = 1 To CInt(MskMes.Text)
                      If XLI_X = 12 Then
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
                              
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & " "
                      Else
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".itpd_cd_estrutSM LIKE (ItensPDiversos.itpd_cd_estrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ") AND ConsORCOrcamentoPAM.pldi_cd_codigo = " & CboPAlternativo.BoundText & ") AS VALOR" & Trim(Str(XLI_X)) & ", "
                              
                          XLT_SQL = XLT_SQL & _
                              "(SELECT  isnull(MAX(orca_vl_administracao),0) FROM " & XLT_CONSULTA & _
                              " WHERE " & XLT_CONSULTA & ".plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%') AND " & _
                              "(" & XLT_CONDICAOORCano(XLI_X) & ")) AS ADMINISTRACAO" & Trim(Str(XLI_X)) & ", "
                      End If
                    Next
              End If
              For XLI_X = CInt(MskMes.Text) + 1 To 12
                 If XLI_X = 12 Then
                    XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & " "
                 Else
                    XLT_SQL = XLT_SQL & _
                        "(0) AS VALOR" & Trim(Str(XLI_X)) & ", "
                 End If
              Next
              XLT_SQL = XLT_SQL & _
                      "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
                      "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
                      "LEFT JOIN RelacaoPlanos ON RelacaoPlanos.pldi_cd_codigo = PlanosDiversos.pldi_cd_codigo " & _
                      "AND RelacaoPlanos.itpd_cd_item = ItensPDiversos.itpd_cd_item " & _
                      "LEFT JOIN PlanoContas ON PlanoContas.plco_cd_Conta = RelacaoPlanos.plco_cd_Conta " & _
                      "WHERE (PlanosDiversos." & XLT_CONDICAOPC & ") " & _
                      "AND ItensPDiversos.pldi_cd_codigo = " & CboPAlternativo.BoundText & " " & _
                      "ORDER BY itpd_cd_estruturado "
              
              FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Anual - Plano Alternativo"
      ElseIf OptAlternativo.Value And OptMensal.Value Then
        'SQL para relatório mensal plano alternativo
        XLT_SQL = _
          "SELECT itpd_cd_estruturado AS plco_cd_estruturado, " & _
                 "itpd_cd_ultnivel AS plco_cd_UltNivel, " & _
                 "itpd_tx_descricao AS plco_tx_DescContabil, " & _
                 "empr_cd_empresa, " & _
                 "itpd_cd_estrutSM AS plco_cd_EstrutSM, " & _
                 "itpd_tx_tipo AS plco_tx_Tipo, " & _
            "(SELECT  isnull(SUM(VALOR),0) FROM " & XLT_CONSULTA & _
              " WHERE " & XLT_CONSULTA & ".itpd_cd_EstrutSM LIKE (ItensPDiversos.itpd_cd_EstrutSM + '%') AND " & _
              "(" & XLT_CONDICAOORC & ")  AND ItensPDiversos.pldi_cd_codigo = " & XLT_CONSULTA & ".pldi_cd_codigo  ) AS VALOR " & _
          "FROM  dbo.ItensPDiversos LEFT OUTER JOIN dbo.PlanosDiversos " & _
            "ON dbo.ItensPDiversos.pldi_cd_codigo = dbo.PlanosDiversos.pldi_cd_codigo " & _
          "WHERE (" & XLT_CONDICAOPC & ") AND ItensPDiversos.pldi_cd_codigo= " & CboPAlternativo.BoundText & " " & _
          "ORDER BY itpd_cd_estruturado "
        FrmVisRelatorios.Caption = "Demonstrativo de Orçamento Mensal"
      End If
      '******************************************************************************************
      
      'Abre o recordset
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
      If OptMensal.Value Then
        XLB_TEMVALOR = False
        While (Not XGO_RSRELATORIO.EOF) And (Not XLB_TEMVALOR)
          If XGO_RSRELATORIO("VALOR").Value <> 0 Then XLB_TEMVALOR = True
          XGO_RSRELATORIO.MoveNext
        Wend
        If Not XLB_TEMVALOR Then
          MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
          Me.MousePointer = vbDefault
          Exit Sub
        End If
      'Henrique Lima - 31/03/09 - Verifica se o relatório possui dados
      ElseIf OptPeriodo.Value = True Or OptSinteticoAnual.Value = True Then
        XLB_TEMVALOR = False
        While (Not XGO_RSRELATORIO.EOF) And (Not XLB_TEMVALOR)
          If XGO_RSRELATORIO("VALOR1").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR2").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR3").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR4").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR5").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR6").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR7").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR8").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR9").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR10").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR11").Value <> 0 Then
            XLB_TEMVALOR = True
          ElseIf XGO_RSRELATORIO("VALOR12").Value <> 0 Then
            XLB_TEMVALOR = True
          End If
          XGO_RSRELATORIO.MoveNext
        Wend
        If Not XLB_TEMVALOR Then
          MsgBox "Não existem registros para serem impressos.", vbInformation, "Relatório sem dados"
          Me.MousePointer = vbDefault
          Exit Sub
        End If
      End If
      Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas where empr_cd_empresa = " & CStr(PCodEmpresa))
      
      'Abre o relatório
      If OptMensal.Value = True Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Mensal.rpt")
      ElseIf OptSinteticoAnual.Value = True Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Anual.rpt")
      ElseIf OptPeriodo.Value = True Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDemOrcamento_Periodo.rpt")
      End If
      
      'Passa o recordset para o relatório
      XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
      
      'Ativa o Relatório
      With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
        .GetItemByName("FiltroCC").Text = Chr(34) + FiltroCCusto + Chr(34)
        .GetItemByName("FiltroMoeda").Text = Chr(34) + FiltroMoeda + Chr(34)
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        If OptAlternativo.Value Then
          .GetItemByName("FTipo").Text = Chr(34) + "PA" + Chr(34)
          .GetItemByName("FiltroPA").Text = Chr(34) + CboPAlternativo.Text + Chr(34)
        Else
          .GetItemByName("FTipo").Text = Chr(34) + "PC" + Chr(34)
        End If
        'Henrique Lima - 31/03/09 - Atribui os meses às colunas
        If OptPeriodo.Value Then
            For XLI_X = 1 To 12
                .GetItemByName("Mes" & XLI_X).Text = Chr(34) + XLT_MESES(XLI_X) + Chr(34)
            Next
        End If
      End With
      
    ' Correção de erro de estouro de indice em XGR_RELATORIO.ParameterFields,
    ' quando o array não tem parametros
    ' -----------------------------------------------------------------------
      If XGR_RELATORIO.ParameterFields.Count > 0 Then
      
'        If CboPcr.BoundText = "" And OptSinteticoAnual.Value Then
'         Solicitação de Geraldo da APAE para que as informações de Administração, Resultado Real e Lucratividade fiquem ocultos.
            XGR_RELATORIO.ParameterFields(1).AddCurrentValue (True)
'        ElseIf CboPcr.BoundText <> "" And OptSinteticoAnual.Value Then
'            XGR_RELATORIO.ParameterFields(1).AddCurrentValue (False)
'        End If

      End If
      
      With FrmVisRelatorios
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        .SubVerRelatorio XGR_RELATORIO, ""
      End With
      
      FrmRelOrcamento.MousePointer = vbDefault
      
  End If
End Sub

Public Sub SubUtilizarIndexador(ByVal FiltroMoeda As String)
'  Dim Sql As String
'  Dim ResCotacao As Object
'  Dim XTipoMoeda, XCodMoeda As String
'
'  'Checar se existe cotação para o período
'  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
'  If DatMoedas.Recordset.Fields("moed_tx_indexacao") = "M" Then
'    Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM cotacoes where ((month(Cotacoes.cota_dt_datacotacao)>= " _
'      & MskMes.Text & "and Year(Cotacoes.cota_dt_datacotacao)= " _
'      & MskAno.Text & " ) or (month(Cotacoes.cota_dt_datacotacao) <= " _
'      & MskMes.Text & " and Year(Cotacoes.cota_dt_datacotacao)= " _
'      & MskAno.Text & ")) and moed_cd_codmoeda = 48"
'  Else
'    If OptCaixa(0).Value = True Then 'Base Caixa
'      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
'        "ConsFINCustosBCaixa ON (cota_dt_datacotacao = dupl_dt_vencimento AND " & _
'        "dupl_tx_status <> 'R') OR (cota_dt_datacotacao = dupl_dt_pagrec AND " & _
'        "dupl_tx_status = 'R') WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
'    Else 'Base Competência
'      Sql = "SELECT Cotacoes.cota_dt_datacotacao FROM Cotacoes RIGHT OUTER JOIN " & _
'        "ConsFINCustosCompetencia ON Cotacoes.cota_dt_datacotacao = " & _
'        "dbo.ConsFINCustosCompetencia.nofi_dt_entrada WHERE moed_cd_codmoeda = " & CboMoedas.BoundText
'      SubQOpenRecordset ResCotacao, Sql, Estatico
'    End If
'    SubQOpenRecordset ResCotacao, Sql, Estatico
'    ResCotacao.MoveFirst
'    If Not ResCotacao.EOF Then
'      If ResCotacao!cota_dt_datacotacao Then
'        MsgBox "Não existe cotacao para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
'        FrmRelOrcamento.MousePointer = vbDefault
'        ResCotacao.Close
'        Exit Sub
'      End If
'    Else
'      MsgBox "Não existem registros para o período selecionado!", vbCritical + vbOKOnly, "ATENÇÃO"
'      FrmRelOrcamento.MousePointer = vbDefault
'      ResCotacao.Close
'      Exit Sub
'    End If
'  End If
'  DatMoedas.Recordset.Bookmark = CboMoedas.SelectedItem
'  XTipoMoeda = DatMoedas.Recordset.Fields("moed_tx_indexacao")
'  XCodMoeda = CboMoedas.BoundText
'  FiltroMoeda = "Indexador: " + CboMoedas.Text
End Sub

Private Sub CmdLimpar2_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr = ""
    MskPcr.PromptInclude = True
End Sub

Private Sub Form_Activate()
  Set Formulario = FrmRelOrcamento
End Sub

Private Sub Form_Load()
    Dim XLT_VARIAVEL As String
    Dim XLT_VARIAVEL2 As String
    
    subManutencaoJanelasAtivas "I", "FrmRelOrcamento"
    
    If Not FunVerifica_Permissao_SemMsg("FrmRelOrcamento", "1") Then
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    Else
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    End If
    subConectarControleDadosNV DatMoedas, "SELECT * FROM Moedas", Estatico
    'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & "ORDER BY cere_cd_estruturado", Estatico
    'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_gestor = " & func_cd_operador & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatPAlternativo, "SELECT * FROM PlanosDiversos WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY pldi_tx_descricao", Estatico
    
    MskAno.Text = Format(Date, "YYYY")
    MskMes.Text = Format(Date, "MM")
    CboPAlternativo.Enabled = False
    Set Formulario = FrmRelOrcamento
    'Henrique Lima - 26/03/09 - Configuração inicial
    mskAnoInicial.Text = CStr(CSng(Format(Date, "YYYY")) - 1)
    mskMesInicial.Text = Format(Date, "MM")
    FraPeriodoInicial.Visible = False
    FraPeriodoFinal.Visible = False
    mskAnoFinal.Enabled = False
    mskMesFinal.Enabled = False
    
End Sub

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    MskPcr.PromptInclude = False
    MskPcr.Text = CboPcr.BoundText
    MskPcr.PromptInclude = True
'    If Len(CboPcr.BoundText) <> 3 Then
'        MskPcr.Text = CboPcr.BoundText
'    End If
  End If
End Sub

Private Sub MskAno_LostFocus()
  If Trim(MskAno.Text) = "" Then
    MsgBox "O ano deve ser definido.", vbCritical + vbOKOnly, "ATENÇÃO"
    MskAno.SetFocus
  End If
  Call subPegaRevisao
End Sub

Private Sub mskAnoInicial_LostFocus()
    'Henrique Lima - 26/03/09 - Validação do campo
    If Trim(mskAnoInicial.Text) <> "" Then
        If (Not IsNumeric(mskAnoInicial.Text)) Then
            MsgBox "Este não é um ano válido.", vbCritical + vbOKOnly, "ATENÇÃO"
            mskAnoInicial.SetFocus
        ElseIf (CInt(mskAnoInicial.Text) < 1) Then
            MsgBox "Este não é um ano válido.", vbCritical + vbOKOnly, "ATENÇÃO"
            mskAnoInicial.SetFocus
        Else
            funSeta_Ano_Final
            funSeta_Mes_Final
            Call subPegaRevisao
        End If
    Else
      MsgBox "Defina o ano.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskAnoInicial.SetFocus
    End If
    'Henrique Lima
End Sub
Private Function funSeta_Ano_Final()
    Dim ano As Single
    If mskMesInicial.Text = 1 Then
        ano = CSng(mskAnoInicial.Text)
        mskAnoFinal.Text = Space(4 - Len(CStr(ano))) + CStr(ano)
    Else
        ano = CSng(mskAnoInicial.Text) + 1
        mskAnoFinal.Text = Space(4 - Len(CStr(ano))) + CStr(ano)
    End If
End Function
Private Function funSeta_Mes_Final()
    Dim Mes As Single
    If mskMesInicial.Text = 1 Then
        mskMesFinal.Text = 12
    Else
        Mes = CSng(mskMesInicial.Text) - 1
        mskMesFinal.Text = Space(2 - Len(CStr(Mes))) + CStr(Mes)
    End If
End Function
Private Sub MskMes_LostFocus()
  If Trim(MskMes.Text) <> "" Then
    If (Not IsNumeric(MskMes.Text)) Or (CInt(MskMes.Text) < 1 Or CInt(MskMes.Text) > 12) Then
      MsgBox "Este não é um mês válido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskMes.SetFocus
    End If
  Else
      MsgBox "Defina o mês.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskMes.SetFocus
  End If
  Call subPegaRevisao
End Sub
'Henrique Lima - 31/03/09 - Valida os campos de data
Private Function FunValidaData() As Boolean
    If ((Trim(mskAnoInicial.Text) <> "") And (Trim(mskAnoFinal.Text) <> "") _
    And (Trim(mskMesInicial.Text) <> "") And (Trim(mskMesFinal.Text) <> "") _
    And (OptPeriodo.Value = True)) Then
        If (CSng(mskAnoInicial.Text) > CSng(mskAnoFinal.Text)) Then
            MsgBox "O ano inicial deve ser menor ou igual ao ano final.", vbCritical + vbOKOnly, "ATENÇÃO"
            mskAnoFinal.SetFocus
            FunValidaData = False
        ElseIf (CSng(mskAnoInicial.Text) + 1 < CSng(mskAnoFinal.Text)) Then
            MsgBox "O intervalo máximo permitido é de um ano.", vbCritical + vbOKOnly, "ATENÇÃO"
            mskAnoFinal.SetFocus
            FunValidaData = False
        ElseIf (CSng(mskAnoInicial.Text) <> CSng(mskAnoFinal.Text)) Then
            If (CSng(mskMesInicial.Text) <= CSng(mskMesFinal.Text)) Then
                MsgBox "O mês final deve ser menor que o mês inicial para anos diferentes.", vbCritical + vbOKOnly, "ATENÇÃO"
                mskMesFinal.SetFocus
                FunValidaData = False
            Else
                FunValidaData = True
            End If
        Else
            If (CSng(mskMesInicial.Text) >= CSng(mskMesFinal.Text)) Then
                MsgBox "O mês final deve ser maior que o mês incial para o mesmo ano.", vbCritical + vbOKOnly, "ATENÇÃO"
                mskMesFinal.SetFocus
                FunValidaData = False
            Else
                FunValidaData = True
            End If
        End If
    Else
        FunValidaData = True
    End If
End Function

Private Sub mskMesInicial_LostFocus()
  'Henrique Lima - 26/03/09 - Validação do campo
  If Trim(mskMesInicial.Text) <> "" Then
    If (Not IsNumeric(mskMesInicial.Text)) Then
      MsgBox "Este não é um mês válido.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskMesInicial.SetFocus
    ElseIf (CInt(mskMesInicial.Text) < 1 Or CInt(mskMesInicial.Text) > 12) Then
      MsgBox "Este não é um mês válido.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskMesInicial.SetFocus
    Else
      funSeta_Ano_Final
      funSeta_Mes_Final
      Call subPegaRevisao
    End If
  Else
      MsgBox "Defina o mês.", vbCritical + vbOKOnly, "ATENÇÃO"
      mskMesInicial.SetFocus
  End If
  'Henrique Lima
End Sub

Private Sub MskPcr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
  MskPcr.PromptInclude = False
  If MskPcr.Text <> "" Then
    MskPcr.Mask = pPCRmascara
    MskPcr.PromptInclude = True
    
    CboPcr.BoundText = MskPcr.Text
    
    If CboPcr.Text = "" Then  'Or Len(Trim(MskPcr.Text)) <> "3"
      MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
      If MskPcr.Visible = True Then MskPcr.SetFocus
    Else
      ChkUltRevisao.Enabled = True
      ChkUltRevisao.Value = 1
      CboRevisao.Enabled = False
      subPegaRevisao
    End If
  Else
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False
  End If
  MskPcr.PromptInclude = True
End Sub

Private Sub OptAlternativo_Click()
    CboPAlternativo.Enabled = True
End Sub

Private Sub OptContabil_Click()
    CboPAlternativo.Enabled = False
End Sub

Private Function funSQLAnualPC(XLT_CONSULTA As String, XLT_CONDICAOORCano As String, XLT_CONDICAOPC As String) As String
End Function



Private Sub OptMensal_Click()
    'Henrique Lima - 26/03/09 - Configurações
    FraPeriodoInicial.Visible = False
    FraPeriodoFinal.Visible = False
    mskMesInicial.Enabled = False
    mskAnoInicial.Enabled = False
    mskMesFinal.Enabled = False
    mskAnoFinal.Enabled = False
    MskAno.Enabled = True
    
    LblRevisao.Enabled = True
    ChkUltRevisao.Enabled = True
    CboRevisao.Enabled = True
    
    MskMes.Text = Format(Date, "MM")
    MskMes.Enabled = True
End Sub

Private Sub OptPeriodo_Click()
    'Henrique Lima - Configurações
    Dim Mes, ano As Single
    
    FraPeriodoInicial.Visible = True
    FraPeriodoFinal.Visible = True
    mskMesInicial.Enabled = True
    mskAnoInicial.Enabled = True
    mskMesFinal.Enabled = True
    mskAnoFinal.Enabled = True
    MskAno.Enabled = False
    MskMes.Enabled = False
    
    If mskMesInicial.Text = 1 Then
        mskMesFinal.Text = 12
        ano = CSng(mskAnoInicial.Text)
        mskAnoFinal.Text = Space(4 - Len(CStr(ano))) + CStr(ano)
    Else
        Mes = CSng(mskMesInicial.Text) - 1
        mskMesFinal.Text = Space(2 - Len(CStr(Mes))) + CStr(Mes)
        ano = CSng(mskAnoInicial.Text) + 1
        mskAnoFinal.Text = Space(4 - Len(CStr(ano))) + CStr(ano)
    End If
    
    LblRevisao.Enabled = False
    ChkUltRevisao.Value = 1
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False
End Sub

Private Sub OptSinteticoAnual_Click()
    'Henrique Lima - 26/03/09 - Configurações
    FraPeriodoInicial.Visible = False
    FraPeriodoFinal.Visible = False
    mskMesInicial.Enabled = False
    mskAnoInicial.Enabled = False
    mskMesFinal.Enabled = False
    mskAnoFinal.Enabled = False
    MskAno.Enabled = True
    
    LblRevisao.Enabled = False
    ChkUltRevisao.Value = 1
    ChkUltRevisao.Enabled = False
    CboRevisao.Enabled = False

    MskMes.Text = 12
    MskMes.Enabled = False

End Sub


