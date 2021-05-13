VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaPCR 
   Caption         =   "Tabela de Centros de Custo"
   ClientHeight    =   10950
   ClientLeft      =   135
   ClientTop       =   1320
   ClientWidth     =   12690
   Icon            =   "TelaPCR.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10950
   ScaleWidth      =   12690
   Visible         =   0   'False
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanTipo 
      Height          =   9050
      Left            =   1560
      TabIndex        =   8
      Top             =   840
      Visible         =   0   'False
      Width           =   7000
      _Version        =   65536
      _ExtentX        =   12347
      _ExtentY        =   15963
      _StockProps     =   15
      Caption         =   " Cadastro de Centro de Custos"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.76
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Conta Corrente Fundo Fixo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   85
         Top             =   7700
         Width           =   6700
         Begin MSDataListLib.DataCombo CboContaCorrenteFF 
            Bindings        =   "TelaPCR.frx":08CA
            DataSource      =   "DatContaCorrenteFF"
            Height          =   315
            Left            =   120
            TabIndex        =   86
            Top             =   255
            Width           =   6015
            _ExtentX        =   10610
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "coco_tx_descricao"
            BoundColumn     =   "coco_cd_codigo"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparContaCorrenteFF 
            Height          =   330
            Left            =   6240
            TabIndex        =   87
            Top             =   240
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "TelaPCR.frx":08EB
            Picture         =   "TelaPCR.frx":0D3D
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Filial"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   82
         Top             =   6900
         Width           =   6700
         Begin MSDataListLib.DataCombo CboFilial 
            Bindings        =   "TelaPCR.frx":0E4F
            DataSource      =   "DatFilial"
            Height          =   315
            Left            =   120
            TabIndex        =   83
            Top             =   255
            Width           =   6015
            _ExtentX        =   10610
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "fili_tx_descricao"
            BoundColumn     =   "fili_cd_filial"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparFilial 
            Height          =   330
            Left            =   6240
            TabIndex        =   84
            Top             =   240
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "TelaPCR.frx":0E67
            Picture         =   "TelaPCR.frx":12B9
         End
      End
      Begin MSAdodcLib.Adodc DatFilial 
         Height          =   375
         Left            =   3240
         Top             =   8640
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   "Adodc2"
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
      Begin VB.TextBox txtInssFaturamento 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   315
         Left            =   2280
         MaxLength       =   7
         TabIndex        =   79
         Top             =   4560
         Width           =   1200
      End
      Begin VB.TextBox txtInssFolha 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   315
         Left            =   5400
         MaxLength       =   7
         TabIndex        =   78
         Top             =   4560
         Width           =   1400
      End
      Begin VB.CheckBox chkDesoneracaoFolha 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Desoneração da Folha?"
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
         Left            =   120
         TabIndex        =   77
         Top             =   4200
         Width           =   2415
      End
      Begin VB.TextBox txtPercentualCofins 
         Height          =   315
         Left            =   5400
         MaxLength       =   7
         TabIndex        =   74
         Top             =   3840
         Width           =   1400
      End
      Begin VB.TextBox txtPercentualPIS 
         Height          =   315
         Left            =   2280
         MaxLength       =   7
         TabIndex        =   72
         Top             =   3840
         Width           =   1200
      End
      Begin VB.TextBox txtPercentualFeriasPagas 
         Height          =   315
         Left            =   5400
         MaxLength       =   7
         TabIndex        =   70
         Top             =   3480
         Width           =   1400
      End
      Begin VB.TextBox TxtCodRelacionamento 
         Height          =   285
         Left            =   2280
         MaxLength       =   6
         TabIndex        =   13
         Top             =   1920
         Width           =   1095
      End
      Begin VB.Frame FraOrcamento 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº da Obra no sistema de Orçamento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   650
         Left            =   120
         TabIndex        =   38
         Top             =   6240
         Width           =   3480
         Begin VB.TextBox TxtNumObra 
            Height          =   315
            Left            =   135
            MaxLength       =   7
            TabIndex        =   19
            Top             =   240
            Width           =   3200
         End
      End
      Begin VB.Frame FraClassEmpObr 
         BackColor       =   &H00E0E0E0&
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
         Height          =   650
         Left            =   3720
         TabIndex        =   45
         Top             =   6240
         Width           =   3100
         Begin VB.ComboBox CboClassEmprObr 
            Height          =   315
            ItemData        =   "TelaPCR.frx":13CB
            Left            =   120
            List            =   "TelaPCR.frx":13D8
            Style           =   2  'Dropdown List
            TabIndex        =   46
            Top             =   240
            Width           =   2850
         End
      End
      Begin VB.Frame FraStatus 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Status:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3480
         TabIndex        =   42
         Top             =   1800
         Width           =   3320
         Begin VB.OptionButton OptInativo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Inativo"
            Height          =   255
            Left            =   2040
            TabIndex        =   44
            Top             =   160
            Width           =   1095
         End
         Begin VB.OptionButton OptAtivo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Ativo"
            Height          =   255
            Left            =   600
            TabIndex        =   43
            Top             =   160
            Value           =   -1  'True
            Width           =   1230
         End
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   285
         Left            =   2280
         MaxLength       =   50
         TabIndex        =   12
         Top             =   1530
         Width           =   4515
      End
      Begin VB.Frame FraClasse 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Classe"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   680
         Left            =   150
         TabIndex        =   39
         Top             =   5520
         Width           =   6685
         Begin VB.OptionButton OptRecEscritural 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Receita Escritural"
            ForeColor       =   &H80000002&
            Height          =   280
            Left            =   4320
            TabIndex        =   18
            Top             =   240
            Width           =   1695
         End
         Begin VB.OptionButton OptNaoRateio 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Não Rateio"
            ForeColor       =   &H80000002&
            Height          =   270
            Left            =   2280
            TabIndex        =   17
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton OptRateio 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Rateio"
            ForeColor       =   &H80000002&
            Height          =   270
            Left            =   480
            TabIndex        =   16
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin Threed.SSCommand CmdLimparRateio 
            Height          =   330
            Left            =   6180
            TabIndex        =   40
            Top             =   180
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "TelaPCR.frx":13F5
            Picture         =   "TelaPCR.frx":1847
         End
      End
      Begin VB.Frame FraControlaEstoque 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Controla Estoque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   2300
         TabIndex        =   34
         Top             =   4920
         Width           =   1785
         Begin VB.OptionButton OptSimControlaEstoque 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Sim"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   230
            Value           =   -1  'True
            Width           =   630
         End
         Begin VB.OptionButton OptNaoControlaEstoque 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Não"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   960
            TabIndex        =   35
            Top             =   230
            Width           =   645
         End
      End
      Begin VB.Frame FraAlmoxafidadoCentral 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Almoxarifado Central:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   150
         TabIndex        =   31
         Top             =   4920
         Width           =   2025
         Begin VB.OptionButton OptNaoAlmoxarifado 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Não"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   1320
            TabIndex        =   33
            Top             =   230
            Width           =   645
         End
         Begin VB.OptionButton OptSimAlmoxarifado 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Sim"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   230
            Value           =   -1  'True
            Width           =   630
         End
      End
      Begin VB.Frame FraTipo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   4200
         TabIndex        =   29
         Top             =   4920
         Width           =   2640
         Begin VB.OptionButton OptSintetico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Sintético"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   1500
            TabIndex        =   15
            Top             =   230
            Width           =   1005
         End
         Begin VB.OptionButton OptAnalitico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Analítico"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Value           =   -1  'True
            Width           =   990
         End
      End
      Begin VB.TextBox TxtResponsavel 
         Height          =   285
         Left            =   2280
         MaxLength       =   15
         TabIndex        =   11
         Top             =   1200
         Width           =   4515
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   2280
         MaxLength       =   50
         TabIndex        =   10
         Top             =   840
         Width           =   4515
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
         Left            =   4800
         TabIndex        =   20
         Top             =   8500
         Width           =   975
      End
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
         Left            =   5850
         TabIndex        =   21
         Top             =   8500
         Width           =   975
      End
      Begin MSMask.MaskEdBox MskPCR 
         Height          =   285
         Left            =   2280
         TabIndex        =   9
         Top             =   480
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   7
         Mask            =   "#####-#"
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimparLinhaNegocio 
         Height          =   330
         Left            =   6450
         TabIndex        =   62
         Top             =   2380
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "TelaPCR.frx":1959
         Picture         =   "TelaPCR.frx":1DAB
      End
      Begin MSDataListLib.DataCombo CboLinhaNegocio 
         Bindings        =   "TelaPCR.frx":1EBD
         Height          =   315
         Left            =   2280
         TabIndex        =   64
         Top             =   2400
         Width           =   4100
         _ExtentX        =   7223
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "line_tx_descricao"
         BoundColumn     =   "line_cd_linhanegocio"
         Text            =   ""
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
      Begin MSAdodcLib.Adodc DatLinhaNegocio 
         Height          =   330
         Left            =   600
         Top             =   8640
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   "DatLinhaNegocio"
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
      Begin MSComCtl2.DTPicker DtpDataCriacao 
         Height          =   315
         Left            =   2280
         TabIndex        =   66
         Top             =   3480
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         Format          =   91750401
         CurrentDate     =   40827
      End
      Begin MSAdodcLib.Adodc DatGestor 
         Height          =   375
         Left            =   1920
         Top             =   8640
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
         Caption         =   "DatGestor"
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
      Begin MSDataListLib.DataCombo CboGestor 
         Bindings        =   "TelaPCR.frx":1EDB
         DataSource      =   "DatGestor"
         Height          =   315
         Left            =   2280
         TabIndex        =   67
         Top             =   3120
         Width           =   4540
         _ExtentX        =   8017
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "func_tx_nome"
         BoundColumn     =   "func_cd_operador"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo CboDiretor 
         Bindings        =   "TelaPCR.frx":1EF3
         DataSource      =   "DatDiretor"
         Height          =   315
         Left            =   2280
         TabIndex        =   75
         Top             =   2760
         Width           =   4540
         _ExtentX        =   8017
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "func_tx_nome"
         BoundColumn     =   "func_cd_operador"
         Text            =   ""
      End
      Begin MSAdodcLib.Adodc DatDiretor 
         Height          =   375
         Left            =   240
         Top             =   8640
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
         Caption         =   "DatDiretor"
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
      Begin MSAdodcLib.Adodc DatContaCorrenteFF 
         Height          =   375
         Left            =   120
         Top             =   8640
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   "DatContaCorrenteFF"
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
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "% INSS Faturamento:"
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
         Left            =   180
         TabIndex        =   81
         Top             =   4560
         Width           =   2055
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "% INSS Folha:"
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
         Left            =   3600
         TabIndex        =   80
         Top             =   4560
         Width           =   1695
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Diretor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1500
         TabIndex        =   76
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "% COFINS:"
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
         Left            =   4080
         TabIndex        =   73
         Top             =   3840
         Width           =   1215
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "% PIS:"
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
         Left            =   1440
         TabIndex        =   71
         Top             =   3840
         Width           =   855
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Gestor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1560
         TabIndex        =   68
         Top             =   3120
         Width           =   735
      End
      Begin VB.Label Label7 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Data Criação:"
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
         Left            =   1020
         TabIndex        =   65
         Top             =   3480
         Width           =   1215
      End
      Begin VB.Label Label6 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Linha de Negócio:"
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
         Left            =   660
         TabIndex        =   63
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label lblCodRelacionamento 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Relacionamento:"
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
         Left            =   60
         TabIndex        =   41
         Top             =   1920
         Width           =   2175
      End
      Begin VB.Label LblExemplo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   270
         Left            =   5280
         TabIndex        =   26
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Endereço:"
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
         Left            =   1260
         TabIndex        =   25
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Responsável:"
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
         Left            =   1020
         TabIndex        =   24
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Descrição:"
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
         Left            =   1020
         TabIndex        =   22
         Top             =   885
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Centro de Custo:"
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
         Left            =   720
         TabIndex        =   23
         Top             =   495
         Width           =   1515
      End
      Begin VB.Label Label9 
         BackColor       =   &H00E0E0E0&
         Caption         =   "% Férias Pagas:"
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
         Left            =   3960
         TabIndex        =   69
         Top             =   3480
         Width           =   1455
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10440
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaPCR.frx":1F0C
      Height          =   315
      Left            =   2817
      TabIndex        =   28
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cere_cd_estruturado"
      BoundColumn     =   "cere_cd_pcr"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   120
      Top             =   2400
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   360
      Left            =   60
      TabIndex        =   7
      Top             =   4140
      Width           =   12645
      _Version        =   65536
      _ExtentX        =   22304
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
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   10200
         Picture         =   "TelaPCR.frx":1F21
         Style           =   1  'Graphical
         TabIndex        =   61
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton CmdAtualizaHab 
         Caption         =   "QD"
         Height          =   330
         Left            =   7230
         TabIndex        =   37
         Top             =   15
         Visible         =   0   'False
         Width           =   435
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
         Left            =   9000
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
         Left            =   6345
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
         Left            =   5100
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
         Left            =   3840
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
         Left            =   2610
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
         Left            =   135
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
         Left            =   1365
         TabIndex        =   1
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdVincularCC 
         Caption         =   "Vincular CC"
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
         Left            =   7680
         TabIndex        =   47
         Top             =   15
         Width           =   1140
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaPCR.frx":20D0
      Height          =   3690
      Left            =   60
      TabIndex        =   30
      Top             =   0
      Width           =   10350
      _ExtentX        =   18256
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Centro de Custo"
      Columns(0).DataField=   "cere_cd_estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "cere_tx_descricao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   16
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "A"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue=   "Analítico"
      Columns(2).ValueItems(0).DisplayValue.vt=   8
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "S"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue=   "Sintético"
      Columns(2).ValueItems(1).DisplayValue.vt=   8
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   2
      Columns(2).Caption=   "Tipo"
      Columns(2).DataField=   "cere_tx_tipo"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Status"
      Columns(3).DataField=   "cere_tx_status"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Código Relacionamento"
      Columns(4).DataField=   "cere_tx_codrelacionamento"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Classe"
      Columns(5).DataField=   "cere_tx_classe"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Responsável"
      Columns(6).DataField=   "cere_tx_responsavel"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   80
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "S"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(7).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(7).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(7).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(7).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(7).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(7).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(7).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(7).ValueItems(0).DisplayValue.vt=   9
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "N"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(7).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(7).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(7).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(7).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(7).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(7).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(7).ValueItems(1).DisplayValue.vt=   9
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   2
      Columns(7).Caption=   "Almoxarifado Central"
      Columns(7).DataField=   "cere_bl_AlmoxCentral"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   80
      Columns(8)._MaxComboItems=   5
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "S"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(8).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(8).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(8).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(8).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(8).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(8).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(8).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(8).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(8).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(8).ValueItems(0).DisplayValue.vt=   9
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "N"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(8).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(8).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(8).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(8).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(8).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(8).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(8).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(8).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(8).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(8).ValueItems(1).DisplayValue.vt=   9
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   2
      Columns(8).Caption=   "Controla Almoxarifado"
      Columns(8).DataField=   "cere_bl_ContrAlmoxarifado"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Endereço"
      Columns(9).DataField=   "cere_tx_endereco"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Código Reduzido"
      Columns(10).DataField=   "cere_cd_pcr"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Classificação Empr/Obr"
      Columns(11).DataField=   "cere_tx_EmpObr"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Linha de Negócio"
      Columns(12).DataField=   "line_tx_descricao"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Data Criação"
      Columns(13).DataField=   "cere_dt_DataCriacao"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Diretor"
      Columns(14).DataField=   "nomeDiretor"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Gestor"
      Columns(15).DataField=   "func_tx_nome"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "% Férias Pagas"
      Columns(16).DataField=   "cere_vl_percentualFeriasPagas"
      Columns(16).NumberFormat=   "Standard"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "% PIS"
      Columns(17).DataField=   "cere_vl_pis"
      Columns(17).NumberFormat=   "Standard"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "% COFINS"
      Columns(18).DataField=   "cere_vl_cofins"
      Columns(18).NumberFormat=   "Standard"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Filial"
      Columns(19).DataField=   "fili_tx_descricao"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "Conta Corrente Fundo Fixo"
      Columns(20).DataField=   "coco_tx_descricao"
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   21
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=21"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1773"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1693"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=5001"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=4921"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=1270"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1191"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=529"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=1799"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=1720"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=529"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(32)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(33)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(35)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(4)._ColStyle=532"
      Splits(0)._ColumnProps(37)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(38)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(39)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(40)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(42)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._ColStyle=532"
      Splits(0)._ColumnProps(44)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(45)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(46)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(47)=   "Column(6).Width=2566"
      Splits(0)._ColumnProps(48)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(49)=   "Column(6)._WidthInPix=2487"
      Splits(0)._ColumnProps(50)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(51)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(52)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(53)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(54)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(55)=   "Column(7).Width=2117"
      Splits(0)._ColumnProps(56)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(57)=   "Column(7)._WidthInPix=2037"
      Splits(0)._ColumnProps(58)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(59)=   "Column(7).AllowSizing=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(61)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(62)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(63)=   "Column(7)._MinWidth=92875760"
      Splits(0)._ColumnProps(64)=   "Column(8).Width=2196"
      Splits(0)._ColumnProps(65)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(66)=   "Column(8)._WidthInPix=2117"
      Splits(0)._ColumnProps(67)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(68)=   "Column(8).AllowSizing=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=529"
      Splits(0)._ColumnProps(70)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(9).Width=4524"
      Splits(0)._ColumnProps(73)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(74)=   "Column(9)._WidthInPix=4445"
      Splits(0)._ColumnProps(75)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(76)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(77)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(78)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(79)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(80)=   "Column(10).Width=2090"
      Splits(0)._ColumnProps(81)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(82)=   "Column(10)._WidthInPix=2011"
      Splits(0)._ColumnProps(83)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(84)=   "Column(10)._ColStyle=528"
      Splits(0)._ColumnProps(85)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(86)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(87)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(88)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(89)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(90)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(91)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(92)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(93)=   "Column(11)._ColStyle=532"
      Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(96)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(97)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(98)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(99)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(100)=   "Column(12)._ColStyle=532"
      Splits(0)._ColumnProps(101)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(102)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(103)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(104)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(105)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(106)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(107)=   "Column(13)._ColStyle=532"
      Splits(0)._ColumnProps(108)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(109)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(110)=   "Column(13)._MinWidth=-1"
      Splits(0)._ColumnProps(111)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(112)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(113)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(114)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(115)=   "Column(14)._ColStyle=529"
      Splits(0)._ColumnProps(116)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(117)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(118)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(119)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(120)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(121)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(122)=   "Column(15)._ColStyle=131601"
      Splits(0)._ColumnProps(123)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(124)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(125)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(126)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(127)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(128)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(129)=   "Column(16)._ColStyle=530"
      Splits(0)._ColumnProps(130)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(131)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(132)=   "Column(16)._MinWidth=-1"
      Splits(0)._ColumnProps(133)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(134)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(135)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(136)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(137)=   "Column(17)._ColStyle=530"
      Splits(0)._ColumnProps(138)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(139)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(140)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(141)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(142)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(143)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(144)=   "Column(18)._ColStyle=530"
      Splits(0)._ColumnProps(145)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(146)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(147)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(148)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(149)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(150)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(151)=   "Column(19)._ColStyle=532"
      Splits(0)._ColumnProps(152)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(153)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(154)=   "Column(20).Width=5001"
      Splits(0)._ColumnProps(155)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(156)=   "Column(20)._WidthInPix=4921"
      Splits(0)._ColumnProps(157)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(158)=   "Column(20)._ColStyle=532"
      Splits(0)._ColumnProps(159)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(160)=   "Column(20).AllowFocus=0"
      Splits(0)._ColumnProps(161)=   "Column(20).Order=21"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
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
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=78,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=70,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=67,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=68,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=69,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=74,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=71,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=72,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=73,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=48,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=49,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=64,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=65,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=54,.parent=13,.alignment=0"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=52,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=53,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=58,.parent=13,.alignment=0"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=56,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=57,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=90,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=87,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=88,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=89,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=110,.parent=13,.alignment=2"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=107,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=108,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=109,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=94,.parent=13,.alignment=2"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=91,.parent=14"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=92,.parent=15,.alignment=2"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=93,.parent=17,.valignment=2"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=98,.parent=13,.alignment=1"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=95,.parent=14"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=96,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=97,.parent=17"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=102,.parent=13,.alignment=1"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=99,.parent=14"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=100,.parent=15"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=101,.parent=17"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=106,.parent=13,.alignment=1"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=103,.parent=14"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=104,.parent=15"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=105,.parent=17"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=114,.parent=13"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=111,.parent=14"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=112,.parent=15"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=113,.parent=17"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=118,.parent=13"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=115,.parent=14"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=116,.parent=15"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=117,.parent=17"
      _StyleDefs(120) =   "Named:id=33:Normal"
      _StyleDefs(121) =   ":id=33,.parent=0"
      _StyleDefs(122) =   "Named:id=34:Heading"
      _StyleDefs(123) =   ":id=34,.parent=33,.alignment=2,.valignment=2,.bgcolor=&H8000000F&"
      _StyleDefs(124) =   ":id=34,.fgcolor=&H80000012&,.wraptext=-1"
      _StyleDefs(125) =   "Named:id=35:Footing"
      _StyleDefs(126) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(127) =   "Named:id=36:Selected"
      _StyleDefs(128) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(129) =   "Named:id=37:Caption"
      _StyleDefs(130) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(131) =   "Named:id=38:HighlightRow"
      _StyleDefs(132) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(133) =   "Named:id=39:EvenRow"
      _StyleDefs(134) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(135) =   "Named:id=40:OddRow"
      _StyleDefs(136) =   ":id=40,.parent=33"
      _StyleDefs(137) =   "Named:id=41:RecordSelector"
      _StyleDefs(138) =   ":id=41,.parent=34"
      _StyleDefs(139) =   "Named:id=42:FilterBar"
      _StyleDefs(140) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanVincularCC 
      Height          =   6135
      Left            =   600
      TabIndex        =   48
      Top             =   0
      Visible         =   0   'False
      Width           =   9705
      _Version        =   65536
      _ExtentX        =   17119
      _ExtentY        =   10821
      _StockProps     =   15
      Caption         =   " Vincular Conta Contábil"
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
      Begin VB.ListBox LstCCNaoVinculadas 
         Height          =   4350
         Left            =   360
         MultiSelect     =   2  'Extended
         Sorted          =   -1  'True
         TabIndex        =   57
         Top             =   840
         Width           =   3855
      End
      Begin VB.CommandButton CmdCancelarVinculacaoCC 
         Caption         =   "Cancelar"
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
         Left            =   5160
         TabIndex        =   53
         Top             =   5520
         Width           =   1095
      End
      Begin VB.CommandButton CmdConfirmarVinculacaoCC 
         Caption         =   "Confirmar"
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
         Left            =   3600
         TabIndex        =   52
         Top             =   5520
         Width           =   1095
      End
      Begin VB.Frame FraCCAssociadas 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Contas Contábeis Associadas"
         Height          =   4815
         Left            =   5400
         TabIndex        =   51
         Top             =   600
         Width           =   4095
         Begin VB.ListBox LstCCVinculadas 
            Height          =   4350
            Left            =   120
            MultiSelect     =   2  'Extended
            Sorted          =   -1  'True
            TabIndex        =   58
            Top             =   240
            Width           =   3855
         End
      End
      Begin VB.Frame FraCCNaoAssociadas 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Contas Contábeis Não Associadas"
         Height          =   4815
         Left            =   240
         TabIndex        =   49
         Top             =   600
         Width           =   4095
      End
      Begin Threed.SSCommand CmdIncluiCC 
         Height          =   480
         Left            =   4560
         TabIndex        =   54
         Top             =   2520
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "TelaPCR.frx":20E5
      End
      Begin Threed.SSCommand CmdExcluiCC 
         Height          =   480
         Left            =   4560
         TabIndex        =   55
         Top             =   3120
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "TelaPCR.frx":29BF
      End
      Begin Threed.SSCommand CmdIncluiTodosCC 
         Height          =   480
         Left            =   4560
         TabIndex        =   59
         Top             =   1920
         Visible         =   0   'False
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "TelaPCR.frx":3299
      End
      Begin Threed.SSCommand CmdExcluiTodosCC 
         Height          =   480
         Left            =   4560
         TabIndex        =   60
         Top             =   3720
         Visible         =   0   'False
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "TelaPCR.frx":3B73
      End
      Begin VB.Label LblCentroCusto 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Label6"
         Height          =   255
         Left            =   1800
         TabIndex        =   56
         Top             =   360
         Width           =   7575
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Centro de Custo:"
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
         Left            =   240
         TabIndex        =   50
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Centro de Custo:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   904
      TabIndex        =   27
      Top             =   3810
      Width           =   1860
   End
End
Attribute VB_Name = "TelaPCR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim Tipos() As String * 1
Dim Quantid As Long
Dim ResFormulario As Object
Dim KeyAscii As Integer
Dim errLoop As ADODB.Error
Dim StrError As String

Dim Chave As Integer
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

Dim XFV_CONTASCONTABEISDISPONIVEIS As XArray
Dim XFV_CONTASCONTABEISVINCULADAS As XArray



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
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True
    
    'Habilita a rotina de vínculação de contas contábeis a CRs apenas para a Costa Andrade:
    If pVinculaCrCc = True Then
        CmdVincularCC.Visible = True
        CmdVincularCC.Enabled = True
    Else
        CmdVincularCC.Visible = False
        CmdVincularCC.Enabled = False
        CmdSair.Left = 7680
    End If
    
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
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdVincularCC.Enabled = False
End Sub
Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaPCR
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
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub chkDesoneracaoFolha_Click()
        
        If (chkDesoneracaoFolha.Value = 1) Then
            txtInssFaturamento.Enabled = True
            txtInssFaturamento.BackColor = &H80000005
            txtInssFaturamento.Text = ""
            txtInssFolha.Enabled = True
            txtInssFolha.BackColor = &H80000005
            txtInssFolha.Text = ""
        Else
            txtInssFaturamento.Enabled = False
            txtInssFaturamento.BackColor = &H8000000F
            txtInssFaturamento.Text = ""
            txtInssFolha.Enabled = False
            txtInssFolha.BackColor = &H8000000F
            txtInssFolha.Text = ""
        End If
End Sub



Private Sub CmdLimparContaCorrenteFF_Click()
    CboContaCorrenteFF.BoundText = 0
    CboContaCorrenteFF.Text = ""
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub txtInssFaturamento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtInssFaturamento_LostFocus()
    If IsNumeric(txtInssFaturamento.Text) Then
        txtInssFaturamento.Text = Format$(txtInssFaturamento.Text, "0.00")
    Else
        txtInssFaturamento.Text = ""
    End If
End Sub


Private Sub txtInssFolha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtInssFolha_LostFocus()
    If IsNumeric(txtInssFolha.Text) Then
        txtInssFolha.Text = Format$(txtInssFolha.Text, "0.00")
    Else
        txtInssFolha.Text = ""
    End If
End Sub



Private Sub CmdAlterar_Click()
    Dim XLO_NOTA As Object
      
    
    If Not FunVerifica_Permissao("TelaPCR", "3") Then
        Exit Sub
    End If
    
    
    TelaPCR.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = Adodc1.Recordset.Fields("cere_cd_PCR")
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 10
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Alteração de Centro de Custo"
    PanTipo.Visible = True
    LblExemplo.Caption = "(Ex.: " & pPCRmascara & ")"
    MskPCR.Mask = ""
    MskPCR.Text = ""
    MskPCR.Mask = pPCRmascara
    MskPCR.PromptInclude = False
    MskPCR.Text = Adodc1.Recordset.Fields("cere_cd_estruturado")
    MskPCR.Enabled = False
    MskPCR.PromptInclude = True
    TxtDescricao.Text = Adodc1.Recordset.Fields("cere_tx_descricao")
    TxtResponsavel.Text = FunNulo(Adodc1.Recordset.Fields("cere_tx_responsavel"))
    TxtEndereco.Text = FunNulo(Adodc1.Recordset.Fields("cere_tx_endereco"))
    TxtNumObra.Text = FunNulo(Adodc1.Recordset.Fields("cere_tx_NumObra"))
    TxtCodRelacionamento.Text = FunNulo(Adodc1.Recordset.Fields("cere_tx_codrelacionamento"))
    txtPercentualFeriasPagas.Text = FunNulo(Adodc1.Recordset.Fields("cere_vl_percentualferiaspagas"))
    txtPercentualPIS.Text = FunNulo(Adodc1.Recordset.Fields("cere_vl_PIS"))
    txtPercentualCofins.Text = FunNulo(Adodc1.Recordset.Fields("cere_vl_COFINS"))
    
    'chkDesoneracaoFolha.Value = IIf(FunNulo(Adodc1.Recordset.Fields("cere_bl_desoneracaoInss")) = "", 0, 1)
    'Cássio 16/12/2013
    If Adodc1.Recordset.Fields("cere_bl_desoneracaoInss") = True Then
        chkDesoneracaoFolha.Value = Checked
    Else
        chkDesoneracaoFolha.Value = Unchecked
    End If
    
    txtInssFaturamento.Text = FunNulo(Adodc1.Recordset.Fields("cere_vl_percentualINSSFaturamento"))
    txtInssFolha.Text = FunNulo(Adodc1.Recordset.Fields("cere_vl_percentualINSSFolha"))
        
     If Not IsNull(Adodc1.Recordset.Fields("cere_dt_datacriacao")) Then
        DtpDataCriacao.Value = Adodc1.Recordset.Fields("cere_dt_datacriacao")
        
    Else
        DtpDataCriacao.Value = ""
    End If
    
    If Not IsNull(Adodc1.Recordset.Fields("func_cd_diretor")) Then
        CboDiretor.BoundText = Adodc1.Recordset.Fields("func_cd_diretor")
    Else
        CboDiretor.BoundText = 0
    End If
    
    
    If Not IsNull(Adodc1.Recordset.Fields("func_cd_gestor")) Then
        CboGestor.BoundText = Adodc1.Recordset.Fields("func_cd_gestor")
    Else
        CboGestor.BoundText = 0
    End If
    
    
    CboLinhaNegocio.Enabled = (Adodc1.Recordset.Fields("cere_tx_tipo") = "A")
        
    If Not IsNull(Adodc1.Recordset.Fields("line_cd_linhanegocio")) Then
        CboLinhaNegocio.BoundText = Adodc1.Recordset.Fields("line_cd_linhanegocio")
    Else
        CboLinhaNegocio.BoundText = 0
    End If
    
    If Not IsNull(Adodc1.Recordset.Fields("fili_cd_filial")) Then
        CboFilial.BoundText = Adodc1.Recordset.Fields("fili_cd_filial")
    Else
        CboFilial.BoundText = 0
    End If
    
    'Filipe Roger 18/11/2015
        If Not IsNull(Adodc1.Recordset.Fields("coco_cd_codigo")) Then
            CboContaCorrenteFF.BoundText = Adodc1.Recordset.Fields("coco_cd_codigo")
        Else
            CboContaCorrenteFF.BoundText = 0
        End If
    'Fim
    
    If FunNulo(Adodc1.Recordset.Fields("cere_tx_EmpObr")) = "E" Then
        CboClassEmprObr.Text = "Empreendimento"
    ElseIf FunNulo(Adodc1.Recordset.Fields("cere_tx_EmpObr")) = "O" Then
        CboClassEmprObr.Text = "Obra"
    End If
    
  
    
    If Adodc1.Recordset.Fields("cere_tx_tipo") = "A" Then
        OptAnalitico.Value = True
    Else
        OptSintetico.Value = True
    End If
        
    If Adodc1.Recordset.Fields("cere_tx_classe") = "Rateio" Then
         OptRateio.Value = True
    ElseIf Adodc1.Recordset.Fields("cere_tx_classe") = "Não Rateio" Then
         OptNaoRateio.Value = True
    ElseIf Adodc1.Recordset.Fields("cere_tx_classe") = "Receita Escritural" Then
         OptRecEscritural.Value = True
    Else
         OptRateio.Value = False
         OptNaoRateio.Value = False
         OptRecEscritural.Value = False
    End If
   
    If Adodc1.Recordset.Fields("cere_tx_status") = "Ativo" Then
         OptAtivo.Value = True
    ElseIf Adodc1.Recordset.Fields("cere_tx_status") = "Inativo" Then
         OptInativo.Value = True
    End If
          
    
    'Verificar se já existe lançamentos relacionados a este centro de resultado
    SubQOpenRecordset XLO_NOTA, "SELECT * FROM Lancamentos " & _
                " WHERE cere_cd_PcrCreditar='" & Adodc1.Recordset.Fields("cere_cd_pcr") & "'" & _
                " OR cere_cd_PcrDebitar='" & Adodc1.Recordset.Fields("cere_cd_pcr") & "'", Estatico
    If Not XLO_NOTA.EOF Then
        FraTipo.Enabled = False
        OptAnalitico.Enabled = False
        OptSintetico.Enabled = False
    Else
        FraTipo.Enabled = True
        OptAnalitico.Enabled = True
        OptSintetico.Enabled = True
    End If
    XLO_NOTA.Close
    
    If XGT_NomeAplic = "QUALIEST" Or _
       XGT_NomeAplic = "ADMGENERICO" Or _
       XGT_NomeAplic = "COMPRAS" Then
        FraAlmoxafidadoCentral.Enabled = True
        'FraAlmoxafidadoCentral.Visible = True
        FraControlaEstoque.Enabled = True
        'FraControlaEstoque.Visible = True
        If Adodc1.Recordset.Fields("cere_bl_AlmoxCentral").Value = "S" Then
            OptSimAlmoxarifado.Value = True
            FraAlmoxafidadoCentral.Enabled = False
            FraControlaEstoque.Enabled = False
        Else
            OptNaoAlmoxarifado.Value = True
            FraAlmoxafidadoCentral.Enabled = True
            FraControlaEstoque.Enabled = True
        End If
        If Adodc1.Recordset.Fields("cere_bl_ContrAlmoxarifado").Value = "S" Then
            OptSimControlaEstoque.Value = True
        Else
            OptNaoControlaEstoque.Value = True
        End If
        If Adodc1.Recordset.Fields("cere_tx_tipo") = "S" Then
            FraAlmoxafidadoCentral.Enabled = False
            FraControlaEstoque.Enabled = False
        End If
    Else
        FraAlmoxafidadoCentral.Enabled = False
       ' FraAlmoxafidadoCentral.Visible = False
        FraControlaEstoque.Enabled = False
       ' FraControlaEstoque.Visible = False
    End If
    
    'FraTipo.Enabled = False
    DesabilitaBotoes
    TDBGrid1.Enabled = False
'    TxtDescricao.SetFocus
    TelaPCR.MousePointer = vbDefault
End Sub

Private Sub CmdAtualizaHab_Click()
    Dim XLO_PCONTAS As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLT_CODEST  As String
    Dim XLT_CARACTER As String
    Dim XLT_PALAVRA As String
    Dim XLI_X As Long
    
    XLT_SQL = "SELECT * FROM CentroResultados ORDER BY cere_cd_Estruturado"
    SubQOpenRecordset XLO_PCONTAS, XLT_SQL, Dinamico
    
    Do While Not XLO_PCONTAS.EOF
        XLT_CODEST = XLO_PCONTAS!cere_cd_Estruturado
        For XLI_X = 1 To Len(XLT_CODEST)
            XLT_CARACTER = Mid(XLT_CODEST, XLI_X, 1)
            If XLT_CARACTER <> "." Then
                XLT_PALAVRA = XLT_PALAVRA + XLT_CARACTER
            End If
        Next
        XLT_PALAVRA = Trim(XLT_PALAVRA)
        XLO_PCONTAS!cere_cd_EstrutSM = XLT_PALAVRA
        XLT_PALAVRA = ""
        XLO_PCONTAS.Update
        XLO_PCONTAS.MoveNext
    Loop
End Sub

Private Sub CmdCancelar_Click()
    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    HabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub CmdCancelarVinculacaoCC_Click()
    PanBotoes.Enabled = True
    PanVincularCC.Visible = False
    HabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub CmdConfirmar_Click()
    Dim XLL_ULTPCR          As Long
    Dim XLI_ULTNIVEL        As Integer
    Dim XLI_TAMNIVEL        As Integer
    Dim XLT_TIPO            As String
    Dim XLT_CLASSE          As String
    Dim XLT_NIVELSUPER      As String
    Dim XLT_ALMOXCENTRAL    As String
    Dim XLT_CONTRESTOQUE    As String
    Dim XLO_EXISTE          As Object
    Dim XLO_ALMOXARIFADO    As Object
    Dim XLO_MATERIAIS       As Object
    Dim XLT_CODESTRUTSM     As String   'Código estruturado do PCR sem máscara
    Dim XLT_STATUSCR        As String
    Dim VLT_MSKPADRAO()     As String
    Dim VLT_MSKDIGITADA()   As String
    Dim x                   As Integer 'sjs
    Dim XLT_CLASS_EMPROBRA  As String * 1 'Declarada em 05/06/08 - Patrícia
    Dim XLO_CONTRATO As New ADODB.Recordset 'Verifica se existem contratos (criados no módulo QualiCapi) utilizando o centro de custo. Se existir, o centro de custo não poderá ser desativado. 18/02/09 - Patrícia.
  
    'On Error GoTo MostraErro
    Me.MousePointer = vbHourglass
    
      
    'Validação da Máscara
    If Me.OptAnalitico.Value = True Then
        If Len(Trim(Me.MskPCR)) <> Len(pPCRmascara) Then
            MsgBox "Esta máscara não é analítica! Favor verificar!", vbCritical + vbOKOnly, "ATENÇÃO"
            Me.MousePointer = vbDefault
            Exit Sub
        End If
    End If
    
    VLT_MSKPADRAO() = Split(pPCRmascara, ".")
    VLT_MSKDIGITADA() = Split(Me.MskPCR, ".")
    
    For x = LBound(VLT_MSKPADRAO) To UBound(VLT_MSKPADRAO)
        If Trim(VLT_MSKDIGITADA(x)) <> "" Then
            If Len(VLT_MSKPADRAO(x)) <> Len(Trim(VLT_MSKDIGITADA(x))) Then
                 MsgBox "Máscara Inválida!", vbCritical + vbOKOnly, "ATENÇÃO"
                 Me.MousePointer = vbDefault
                 Exit Sub
            End If
        End If
    Next
    
    'Verifica se uma conta anterior já foi cadastrada
    XLT_NIVELSUPER = FunVerificaContaAnt(MskPCR.Text)
    If XLT_NIVELSUPER <> "" Then
        XGT_SQL = "SELECT * FROM CentroResultados WHERE cere_cd_estruturado = '" & _
        XLT_NIVELSUPER & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        If XLO_EXISTE.EOF Then
           MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskPCR.SetFocus
           XLO_EXISTE.Close
           Exit Sub
        End If
        XLO_EXISTE.Close
    End If
    
'*****Inserido por Patrícia em 05/06/2008****
  'Classificação da Conta - Se é conta de Empreendimento, Obra ou sem Classificação
  If CboClassEmprObr.ListIndex = 1 Then
        XLT_CLASS_EMPROBRA = "E"
  ElseIf CboClassEmprObr.ListIndex = 2 = True Then
        XLT_CLASS_EMPROBRA = "O"
       Else
        XLT_CLASS_EMPROBRA = ""
  End If
'********************************************

    
    
    'Função para verificar preenchimento dos campos obrigatórios
    MskPCR.PromptInclude = False
    XLT_CODESTRUTSM = MskPCR.Text
    If MskPCR.Text = "" Or TxtDescricao.Text = "" Then
        MsgBox "O preenchimento dos campos Centro de Custo e  Descrição são obrigatórios.", _
        vbCritical + vbOKOnly, "ATENÇÃO"
         MskPCR.PromptInclude = True
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    MskPCR.PromptInclude = True
    
    If PanTipo.Tag = "I" Then
        XGT_SQL = "SELECT * FROM CentroResultados WHERE cere_cd_estruturado = '" & _
        MskPCR.Text & "' and empr_cd_empresa=" & PCodEmpresa
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            MsgBox "Este Centro de Custo já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskPCR.SetFocus
            XLO_EXISTE.Close
            Me.MousePointer = vbDefault
            Exit Sub
        End If
        XLO_EXISTE.Close
    End If
        
   If OptAnalitico Then
        XLT_TIPO = "A"
   Else
        XLT_TIPO = "S"
   End If

   If OptAtivo Then
            XLT_STATUSCR = "A"
   Else
        XGT_SQL = "SELECT * FROM ConsCAPContratos WHERE cere_cd_Pcr = " & Adodc1.Recordset.Fields("cere_cd_Pcr") 'Linhas de código inseridas em 18/02/09 - Patrícia
        SubQOpenRecordset XLO_CONTRATO, XGT_SQL, Estatico
        If Not (XLO_CONTRATO.EOF) Then
            XLT_STATUSCR = "A"
            MsgBox "O centro de custo não pode ser desativado, pois está sendo utilizado em contratos do sistema QualiCapi.", vbOKOnly, "ATENÇÃO"
        Else
            XLT_STATUSCR = "I"
        End If
   End If
   
   If OptRateio.Value = True Then
        XLT_CLASSE = "R"
   End If
   
   If OptNaoRateio.Value = True Then
        XLT_CLASSE = "NR"
   End If
    
   If OptRecEscritural.Value = True Then
       XLT_CLASSE = "RE"
   End If
    
   If chkDesoneracaoFolha.Value = Checked And (txtInssFaturamento.Text = "" Or txtInssFolha.Text = "") Then
        MsgBox "Os campos INSS Faturamento e INSS Folha são obrigatórios quando o campo Desoneração da Folha estiver marcado.", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
   End If

    XLI_ULTNIVEL = FunDefineUltimoNivel(MskPCR.Text)
    XLI_TAMNIVEL = FunTamanhoNivel(MskPCR.Text, XLI_ULTNIVEL)
    'ALMOXARIFADO
    If XGT_NomeAplic = "QUALIEST" Or _
       XGT_NomeAplic = "ADMGENERICO" Or _
       XGT_NomeAplic = "COMPRAS" Then
        'VERIFICA SE EXISTE PELO MENOS UM ALMOXARIFADO CENTRAL
        'controla estoque
        If OptSimControlaEstoque.Value Then
            XLT_CONTRESTOQUE = "S"
        Else
            XLT_CONTRESTOQUE = "N"
        End If
        'almoxarifado central
        If OptSimAlmoxarifado.Value Then
            XLT_ALMOXCENTRAL = "S"
            XLT_CONTRESTOQUE = "S"
        Else
            XGT_SQL = "SELECT COUNT(*) AS NAlmoxarifado FROM centroresultados WHERE cere_bl_AlmoxCentral='S'"
            SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Estatico
            If XLO_ALMOXARIFADO.Fields("NAlmoxarifado").Value = 0 Then
                MsgBox "Pelo menos um Centro de Resultado deve Representar o Almoxarifado Central", _
                vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XLT_ALMOXCENTRAL = "N"
        End If
    Else
        XLT_ALMOXCENTRAL = "N"
        XLT_CONTRESTOQUE = "N"
    End If
    Conexao.BeginTrans
    If PanTipo.Tag = "I" Then
        XLL_ULTPCR = FunPegaUltimo("ulti_cd_pcr")
        Call subGuardaUltimo("ulti_cd_pcr", XLL_ULTPCR)
        'Inserido o campo cere_tx_EmpObr em 05/06/08 - Patrícia
        XGT_SQL = "INSERT INTO CentroResultados (" & _
                      "cere_cd_pcr, " & _
                      "cere_cd_estruturado, " & _
                      "cere_cd_estrutSM, " & _
                      "cere_tx_descricao, " & _
                      "cere_tx_responsavel, " & _
                      "cere_tx_endereco, " & _
                      "cere_tx_codrelacionamento, " & _
                      "cere_tx_NumObra, " & _
                      "cere_cd_ultnivel, " & _
                      "cere_tx_tipo, " & _
                      "cere_tx_classe, " & _
                      "empr_cd_empresa, " & _
                      "cere_bl_AlmoxCentral, " & _
                      "cere_bl_ContrAlmoxarifado, " & _
                      "cere_tx_status, " & _
                      "cere_tx_EmpObr, " & _
                      "cere_nr_TamNivel," & _
                      "cere_dt_DataCriacao," & _
                      "func_cd_gestor," & _
                      "cere_vl_percentualFeriasPagas," & _
                      "cere_vl_pis, " & _
                      "cere_vl_cofins, " & _
                      "func_cd_diretor, "
        XGT_SQL = XGT_SQL & _
                      "cere_bl_desoneracaoInss, " & _
                      "cere_vl_percentualINSSFaturamento, " & _
                      "cere_vl_percentualINSSFolha, " & _
                      "line_cd_linhanegocio, " & _
                      "fili_cd_filial," & _
                      "coco_cd_codigo)"
        XGT_SQL = XGT_SQL & _
                  "VALUES (" & _
                      Str(XLL_ULTPCR) & ",'" & _
                      MskPCR.Text & "','" & _
                      XLT_CODESTRUTSM & "','" & _
                      FunNulo(TxtDescricao.Text) & "','" & _
                      FunNulo(TxtResponsavel.Text) & "','" & _
                      FunNulo(TxtEndereco.Text) & "','" & _
                      FunNulo(TxtCodRelacionamento.Text) & "','" & _
                      FunNulo(TxtNumObra.Text) & "'," & _
                      XLI_ULTNIVEL & ",'" & _
                      XLT_TIPO & "', '" & _
                      XLT_CLASSE & "', " & _
                      PCodEmpresa & ",'" & _
                      XLT_ALMOXCENTRAL & "','" & _
                      XLT_CONTRESTOQUE & "', '" & _
                      XLT_STATUSCR & "', '" & _
                      FunNulo(XLT_CLASS_EMPROBRA) & "', '" & _
                      XLI_TAMNIVEL & "', " & _
                      FunNuloData(DtpDataCriacao.Value, NomeSgbd) & "," & _
                      IIf(CboGestor.BoundText = "", "Null", "'" & CboGestor.BoundText & "'") & "," & _
                      Replace(FunNuloBancoVal(txtPercentualFeriasPagas.Text), ",", ".") & "," & _
                      Replace(FunNuloBancoVal(txtPercentualPIS.Text), ",", ".") & "," & _
                      Replace(FunNuloBancoVal(txtPercentualCofins.Text), ",", ".") & "," & _
                      IIf(CboDiretor.BoundText = "", "Null", "'" & CboDiretor.BoundText & "'") & ","
        XGT_SQL = XGT_SQL & _
                      chkDesoneracaoFolha.Value & "," & _
                      Replace(FunNuloBancoVal(txtInssFaturamento.Text), ",", ".") & "," & _
                      Replace(FunNuloBancoVal(txtInssFolha.Text), ",", ".") & "," & _
                      IIf(CboLinhaNegocio.BoundText = "", "Null", "'" & CboLinhaNegocio.BoundText & "'") & "," & _
                      IIf(CboFilial.BoundText = "", "Null", "'" & CboFilial.BoundText & "'") & "," & _
                      IIf(CboContaCorrenteFF.BoundText = "", "Null", "'" & CboContaCorrenteFF.BoundText & "'") & ")"
'
'            If CStr(CboLinhaNegocio.BoundText) <> "" Then
'                XGT_SQL = XGT_SQL & ", " & CboLinhaNegocio.BoundText & ")"
'            Else
'                XGT_SQL = XGT_SQL & ", null)"
'            End If
'
                      
        Conexao.Execute XGT_SQL
        
        If OptSimAlmoxarifado = True Then
          XGT_ALMOXARIFADOCENTRAL = XLL_ULTPCR
        End If
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    Else    'Alteração
        If FunNulo(XLT_CLASS_EMPROBRA) = "" Then
            XLT_CLASS_EMPROBRA = Null
        End If
        'Inserido o campo cere_tx_EmpObr em 05/06/08 - Patrícia
        XGT_SQL = "UPDATE CentroResultados SET" & _
                        " cere_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "'," & _
                        " cere_tx_responsavel = '" & FunNulo(TxtResponsavel.Text) & "'," & _
                        " cere_tx_endereco = '" & FunNulo(TxtEndereco.Text) & "'," & _
                        " cere_tx_NumObra = '" & FunNulo(TxtNumObra.Text) & "'," & _
                        " cere_tx_codrelacionamento = '" & FunNulo(TxtCodRelacionamento.Text) & "'," & _
                        " cere_tx_tipo='" & XLT_TIPO & "', " & _
                        " cere_tx_classe='" & XLT_CLASSE & "', " & _
                        " cere_bl_AlmoxCentral='" & XLT_ALMOXCENTRAL & "', " & _
                        " cere_bl_ContrAlmoxarifado = '" & XLT_CONTRESTOQUE & "', " & _
                        " cere_tx_status = '" & XLT_STATUSCR & "', " & _
                        " cere_cd_EstrutSM = '" & XLT_CODESTRUTSM & "', " & _
                        " cere_tx_EmpObr = '" & FunNulo(XLT_CLASS_EMPROBRA) & "'," & _
                        " cere_vl_PercentualFeriasPagas = " & Replace(FunNuloBancoVal(txtPercentualFeriasPagas.Text), ",", ".") & "," & _
                        " cere_vl_pis = " & Replace(FunNuloBancoVal(txtPercentualPIS.Text), ",", ".") & "," & _
                        " cere_vl_cofins = " & Replace(FunNuloBancoVal(txtPercentualCofins.Text), ",", ".") & "," & _
                        " func_cd_gestor = " & IIf(CboGestor.BoundText = "", "Null", "'" & CboGestor.BoundText & "'") & ", " & _
                        " func_cd_diretor = " & IIf(CboDiretor.BoundText = "", "Null", "'" & CboDiretor.BoundText & "'") & ", " & _
                        " cere_bl_desoneracaoInss = " & chkDesoneracaoFolha.Value & "," & _
                        " cere_vl_percentualINSSFaturamento = " & Replace(FunNuloBancoVal(txtInssFaturamento.Text), ",", ".") & "," & _
                        " cere_vl_percentualINSSFolha = " & Replace(FunNuloBancoVal(txtInssFolha.Text), ",", ".") & "," & _
                        " line_cd_linhanegocio = " & IIf(CboLinhaNegocio.BoundText = "", "Null", "'" & CboLinhaNegocio.BoundText & "'") & ", " & _
                        " fili_cd_filial = " & IIf(CboFilial.BoundText = "", "Null", "'" & CboFilial.BoundText & "'") & ", " & _
                        " coco_cd_codigo = " & IIf(CboContaCorrenteFF.BoundText = "", "Null", "'" & CboContaCorrenteFF.BoundText & "'") & ""

'                        If CStr(CboLinhaNegocio.BoundText) <> "" Then
'                            XGT_SQL = XGT_SQL & "line_cd_linhanegocio =  " & CboLinhaNegocio.BoundText
'                        Else
'                            XGT_SQL = XGT_SQL & "line_cd_linhanegocio =  null "
'                        End If

                        XGT_SQL = XGT_SQL & " WHERE cere_cd_PCR = '" & PanTipo.Tag & "'"
        Conexao.Execute XGT_SQL
        
        If OptSimAlmoxarifado = True Then
          XGT_ALMOXARIFADOCENTRAL = PanTipo.Tag
        End If
        
    End If
    
    
    
    If XGT_NomeAplic = "QUALIEST" Or _
       XGT_NomeAplic = "ADMGENERICO" Or _
       XGT_NomeAplic = "COMPRAS" Then
        If XLT_ALMOXCENTRAL = "S" Then
            'O controle do almoxarifado central deve ser por empresa
            XGT_SQL = "UPDATE Centroresultados " & _
                  "SET cere_bl_AlmoxCentral='N'" & _
                  " WHERE empr_cd_empresa = " & PCodEmpresa
            Conexao.Execute XGT_SQL
            XGT_SQL = "UPDATE CentroResultados " & _
                  "SET cere_bl_AlmoxCentral='S', cere_bl_ContrAlmoxarifado='S' "
            If PanTipo.Tag = "I" Then
                XGT_SQL = XGT_SQL & "WHERE cere_cd_PCR = '" & Trim(Str(XLL_ULTPCR)) & "'"
            Else
                XGT_SQL = XGT_SQL & "WHERE cere_cd_PCR = '" & PanTipo.Tag & "'"
            End If
            Conexao.Execute XGT_SQL
        End If
        'ATUALIZAÇÃO DE SALDO
        If XLT_CONTRESTOQUE = "S" Then
            If PanTipo.Tag = "I" Then
                XGT_SQL = "INSERT INTO SaldoMateriais ( mate_cd_Reduzido, cere_cd_Pcr  ) " & _
                      "SELECT mate_cd_reduzido, '" & Trim(Str(XLL_ULTPCR)) & "' From Materiais"
                Conexao.Execute XGT_SQL
            Else
                XGT_SQL = "SELECT mate_cd_Reduzido FROM materiais"
                SubQOpenRecordset XLO_MATERIAIS, XGT_SQL, Estatico
                'XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & PanTipo.Tag & "'"
                If Not XLO_MATERIAIS.EOF Then
                    XLO_MATERIAIS.MoveFirst
                    Do While Not XLO_MATERIAIS.EOF
                        'XLO_Almoxarifado.MoveFirst
                        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & PanTipo.Tag & "' AND mate_cd_reduzido=" & XLO_MATERIAIS!mate_cd_Reduzido
                        SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Dinamico
                        'XLO_ALMOXARIFADO.Find "cere_cd_Pcr='" & PanTipo.Tag & "' AND mate_cd_reduzido=" & XLO_MATERIAIS!mate_cd_Reduzido
                        If XLO_ALMOXARIFADO.EOF Then
                            XLO_ALMOXARIFADO.AddNew
                            XLO_ALMOXARIFADO!cere_cd_Pcr = PanTipo.Tag
                            XLO_ALMOXARIFADO!mate_cd_Reduzido = XLO_MATERIAIS!mate_cd_Reduzido
                            XLO_ALMOXARIFADO!mate_cd_Reduzido = XLO_MATERIAIS!mate_cd_Reduzido
                            XLO_ALMOXARIFADO.Update
                            XLO_ALMOXARIFADO.MoveFirst
                        End If
                        XLO_MATERIAIS.MoveNext
                    Loop
                End If
            End If
        End If
    End If
    Conexao.CommitTrans
    If PanTipo.Tag = "I" Then
        FRM_Quantid = funOperacaoQuantid("+")
    End If
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    If PanTipo.Tag <> "I" Then
        cboLocalizar.BoundText = PanTipo.Tag
        If cboLocalizar.SelectedItem <> Null Then
            Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
    End If
    
    PanTipo.Visible = False
    PanTipo.Enabled = False
    PanBotoes.Enabled = True
    HabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    
    Me.MousePointer = vbDefault
    Exit Sub
    
MostraErro:

   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each errLoop In Conexao.Errors
      StrError = "Error #" & errLoop.Number & vbCr & _
         "   " & errLoop.Description & vbCr & _
         "   (Source: " & errLoop.Source & ")" & vbCr & _
         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
         "   (NativeError: " & errLoop.NativeError & ")" & vbCr

   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
   Next

   Resume Next

    
End Sub

Private Sub CmdConfirmarVinculacaoCC_Click()
    Dim XLO_VinculaCC As Object
    Dim XLI_INDICE As Integer
    Dim XLT_CodCC As String
    
    'Exclui todos os vínculos do CR:
    XGT_SQL = "DELETE FROM PlCCRContaContabil WHERE cere_cd_Pcr = '" & TDBGrid1.Columns("cere_cd_Pcr") & "'" & _
                " AND empr_cd_empresa = " & PCodEmpresa
    Conexao.Execute XGT_SQL
    
    'Recadastra os vínculos do CR (que estão na lista CC Não Vinculadas):
    For XLI_INDICE = 0 To LstCCVinculadas.ListCount - 1
        LstCCVinculadas.ListIndex = XLI_INDICE
        XLT_CodCC = Left(LstCCVinculadas.Text, InStr(1, LstCCVinculadas.Text, "-") - 2)
        XGT_SQL = "INSERT INTO PlCCRContaContabil (plco_cd_CodReduzido, cere_cd_Pcr, empr_cd_empresa) VALUES (" & _
                  "'" & XLT_CodCC & "', " & TDBGrid1.Columns("cere_cd_Pcr") & ", " & PCodEmpresa & ")"
        Conexao.Execute XGT_SQL
    Next
    
    PanBotoes.Enabled = True
    PanVincularCC.Visible = False
    HabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdExcluiCC_Click()
    If DesvinculaCC(TDBGrid1.Columns("cere_cd_Pcr"), Left(LstCCVinculadas.Text, InStr(1, LstCCVinculadas.Text, "-") - 2)) = False Then
        LstCCNaoVinculadas.AddItem LstCCVinculadas.Text
        LstCCVinculadas.RemoveItem LstCCVinculadas.ListIndex
        
        If LstCCVinculadas.ListCount = 0 Then
            CmdExcluiCC.Enabled = False
            CmdExcluiTodosCC.Enabled = False
        End If
        
        CmdIncluiCC.Enabled = True
        CmdIncluiTodosCC.Enabled = True
    Else
        MsgBox "Existem notas fiscais distribuídas para este Centro de Custo e esta Conta Contábil. A Conta Contábil não poderá ser desvinculada.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
End Sub
Private Function DesvinculaCC(ByVal Cr As String, ByVal Cc As String) As Boolean
    Dim XLO_ExisteNF As Object
    XGT_SQL = "select distribuicao.nofi_cd_notafiscal From distribuicao" & _
                " inner join planocontas on distribuicao.plco_cd_conta = planocontas.plco_cd_conta" & _
                " inner join notasfiscais on notasfiscais.nofi_cd_notafiscal = distribuicao.nofi_cd_notafiscal where" & _
                " distribuicao.cere_cd_Pcr = " & Cr & _
                " and planocontas.plco_cd_CodReduzido = " & Cc & _
                " and notasfiscais.nofi_dt_emissao >= " & Data_VinculoCRCC & _
                " and planocontas.empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_ExisteNF, XGT_SQL, Estatico
    
    If Not XLO_ExisteNF.EOF Then
        DesvinculaCC = True
    Else
        DesvinculaCC = False
    End If
    
    XLO_ExisteNF.Close
    
End Function

Private Sub CmdExcluiTodosCC_Click()
    Dim XLI_INDICE As Integer
    
    For XLI_INDICE = 0 To LstCCVinculadas.ListCount - 1
        LstCCVinculadas.ListIndex = XLI_INDICE
        LstCCNaoVinculadas.AddItem LstCCVinculadas.Text
    Next
    
    LstCCVinculadas.Clear
    CmdExcluiCC.Enabled = False
    CmdExcluiTodosCC.Enabled = False
    CmdIncluiCC.Enabled = True
    CmdIncluiTodosCC.Enabled = True
    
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
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "C. de Custos " + "(" + PEmpresa + ")")
    HabilitaBotoes

'    TelaPCR.MousePointer = vbHourglass
'
'    Dim GuardaY As Single
'    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
'    Dim TitRel As String
'    Dim RecebeCampo As Variant
'    Dim GuardaX As Single, GuardaYInicial As Single
'    Dim QuebraY As Single
'    Dim ImprimirLinha As Boolean
'
'    If MsgBox("Confirma emissão dos dados apresentados na tela para impressora?", vbQuestion + vbOKCancel, "ATENÇÃO") = vbCancel Then Exit Sub
'
'    TitRel = "Listagem de Centros de Resultados"
'
'    Printer.ScaleMode = 7  'vbCentimeters
'
'    Printer.Orientation = 1  'Landscape
'    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
'    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
'
'    subRodape 2, AltPapel, TitRel
'    subCabecalho_Listagem_Relatorio TitRel
'    GuardaY = Printer.CurrentY
'    GuardaYInicial = Printer.CurrentY
'
'    AreaImpressao = AltPapel - AltRodape      ' Variável setada em subRodape()
'
''****************************
'' Dados mantidos como exemplo
''****************************
'    suubImprimeLinha 2, 20, 6
'    GuardaY = Printer.CurrentY + 0.1
'    subImprimeTexto "PCR", 2, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "DESCRIÇÃO", 5, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "RESPONSÁVEL", 12.5, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "ENDEREÇO", 16.5, GuardaY, 9, "Arial", True, False
'    suubImprimeLinha 2, 20, 6
'    GuardaY = Printer.CurrentY + 0.1
'    Printer.CurrentY = Printer.CurrentY + 0.1
'    Printer.Print ""
'
'    If Not (Adodc1.Recordset.EOF And Adodc1.Recordset.BOF) Then
'        Adodc1.Recordset.MoveFirst
'        ImprimirLinha = False
'        While Not Adodc1.Recordset.EOF
'             If Printer.CurrentY >= (AreaImpressao - 0.7) Then
'                Printer.NewPage
'                subRodape 2, AltPapel, TitRel
'                subCabecalho_Listagem_Relatorio (TitRel)
'
'                suubImprimeLinha 2, 20, 6
'                GuardaY = Printer.CurrentY + 0.1
'                subImprimeTexto "PCR", 2, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "DESCRIÇÃO", 5, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "RESPONSÁVEL", 12.5, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "ENDEREÇO", 16.5, GuardaY, 9, "Arial", True, False
'                suubImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'                Printer.Print ""
'            End If
'
'            If ImprimirLinha Then
'                suubImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'            End If
'
'            GuardaY = Printer.CurrentY
'            RecebeCampo = Adodc1.Recordset.Fields("cere_cd_estruturado")
'            subQuebraTexto funNulo(RecebeCampo), 2, 2.5, 8, "Arial", False, False
'            QuebraY = Printer.CurrentY
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("cere_tx_descricao")
'            subQuebraTexto funNulo(RecebeCampo), 5, 7, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("cere_tx_responsavel")
'            subQuebraTexto funNulo(RecebeCampo), 12.5, 3.5, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("cere_tx_endereco")
'            subQuebraTexto funNulo(RecebeCampo), 16.5, 3.5, 8, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'            Printer.CurrentY = Printer.CurrentY + 0.1
'            Adodc1.Recordset.MoveNext
'        Wend
'        Adodc1.Recordset.MoveFirst
'    Else
'        Printer.Print ""
'    End If
'    Printer.EndDoc
'    TelaPCR.MousePointer = vbDefault
End Sub
Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdIncluiCC_Click()
    Dim primeiroSelecionado, selecionados, i As Integer
    primeiroSelecionado = 0
    
    selecionados = LstCCNaoVinculadas.SelCount
    
    While (LstCCNaoVinculadas.Selected(primeiroSelecionado) = False)
        primeiroSelecionado = primeiroSelecionado + 1
    Wend

    For i = primeiroSelecionado To primeiroSelecionado + selecionados - 1
        LstCCVinculadas.AddItem LstCCNaoVinculadas.List(i)
    Next
    
    For i = primeiroSelecionado + selecionados - 1 To primeiroSelecionado Step -1
        LstCCNaoVinculadas.RemoveItem i
    Next
    
    If LstCCNaoVinculadas.ListCount = 0 Then
        CmdIncluiCC.Enabled = False
        CmdIncluiTodosCC.Enabled = False
    End If
    
    CmdExcluiCC.Enabled = True
    CmdExcluiTodosCC.Enabled = True
    
End Sub

Private Sub CmdIncluiTodosCC_Click()
    Dim XLI_INDICE As Integer
    
    For XLI_INDICE = 0 To LstCCNaoVinculadas.ListCount - 1
        LstCCNaoVinculadas.ListIndex = XLI_INDICE
        LstCCVinculadas.AddItem LstCCNaoVinculadas.Text
    Next
    
    LstCCNaoVinculadas.Clear
    CmdIncluiCC.Enabled = False
    CmdIncluiTodosCC.Enabled = False
    CmdExcluiCC.Enabled = True
    CmdExcluiTodosCC.Enabled = True
    
End Sub

Private Sub CmdLimparLinhaNegocio_Click()
    CboLinhaNegocio.BoundText = 0
    CboLinhaNegocio.Text = ""
End Sub

Private Sub CmdLimparRateio_Click()
OptRateio.Value = False
OptNaoRateio.Value = False
OptRecEscritural.Value = False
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
    
    Set Formulario = TelaPCR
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
    Dim Houve_Erro As Integer
    Dim XLO_EXISTE As Object
    Dim Posicao As Variant

    If Not FunVerifica_Permissao("TelaPCR", "4") Then
        Exit Sub
    End If
        
    Houve_Erro = False
    
    DesabilitaBotoes
    
    Posicao = Adodc1.Recordset.Bookmark
    
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical + vbDefaultButton2, "CUIDADO") = vbYes Then 'Confirma exclusão
       On Error GoTo RotuloErro
       'Checar se existem lançamentos relacionados com este PCR
       XGT_SQL = "SELECT * FROM EntradaMateriais WHERE cere_cd_PCRentrada = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "' OR cere_cd_PCRSaida = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "'"
       SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
       If Not XLO_EXISTE.EOF Then
           MsgBox "Existem Entradas de Materias cadastradas para este Centro de Custo. O mesmo não poderá ser excluído.", vbCritical + vbOKOnly, "ATENÇÃO"
           XLO_EXISTE.Close
           HabilitaBotoes
           Exit Sub
       End If
       XLO_EXISTE.Close
       XGT_SQL = "SELECT * FROM SaidaMateriais WHERE cere_cd_PCRorigem = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "' OR cere_cd_PCRDestino = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "'"
       SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
       If Not XLO_EXISTE.EOF Then
           MsgBox "Existem Saídas de Materias cadastradas para este Centro de Custo. O mesmo não poderá ser excluído.", vbCritical + vbOKOnly, "ATENÇÃO"
           XLO_EXISTE.Close
           HabilitaBotoes
           Exit Sub
       End If
       XLO_EXISTE.Close
       XGT_SQL = "SELECT * FROM Distribuicao WHERE cere_cd_PCR = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "'"
       SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
       If Not XLO_EXISTE.EOF Then
           MsgBox "Existem Notas Fiscais cadastradas para este Centro de Custo. O mesmo não poderá ser excluído.", vbCritical + vbOKOnly, "ATENÇÃO"
           XLO_EXISTE.Close
           HabilitaBotoes
           Exit Sub
       End If
       XLO_EXISTE.Close
       
       Conexao.BeginTrans
       Conexao.Execute "DELETE FROM SaldoMateriais WHERE cere_cd_pcr = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "'"
       Conexao.Execute "DELETE FROM CentroResultados WHERE cere_cd_pcr = '" & Adodc1.Recordset.Fields("cere_cd_pcr").Value & "'"
       Conexao.CommitTrans

       If Houve_Erro = False Then
          FRM_Quantid = funOperacaoQuantid("-")
          subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
       End If
    End If
    
    HabilitaBotoes
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    'Posicionando o cursor na linha anterior - Lucas Santiago 22.01.09
    If Posicao > 1 Then
        Adodc1.Recordset.Bookmark = Posicao - 1
    End If
    
    Exit Sub
    
RotuloErro:
   MsgBox "O Centro de Custo não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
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
    Dim XLO_ALMOXARIFADO As Object
    
    If Not FunVerifica_Permissao("TelaPCR", "2") Then
        Exit Sub
    End If
        
    TelaPCR.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "I"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 10
'    PanTipo.Top = (PanTipo.Height - TDBGrid1.Height) / 10
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Inserção de Centro de Custo"
    PanTipo.Visible = True
    LblExemplo.Caption = "(Ex.: " & pPCRmascara & ")"
    MskPCR.Enabled = True
    MskPCR.PromptInclude = False
    MskPCR.Text = ""
      MskPCR.PromptInclude = True
    'MskPcr.Mask = ""
    'MskPcr.Text = ""
    MskPCR.Mask = pPCRmascara
    TxtDescricao.Text = ""
    TxtResponsavel.Text = ""
    TxtEndereco.Text = ""
    TxtCodRelacionamento = ""
    TxtNumObra.Text = ""
    txtPercentualFeriasPagas.Text = ""
    txtPercentualCofins.Text = ""
    txtPercentualPIS.Text = ""
    chkDesoneracaoFolha.Value = 0
    CboGestor.BoundText = 0
    CboDiretor.BoundText = 0
    CboFilial.BoundText = 0
    CboContaCorrenteFF.BoundText = 0
    DesabilitaBotoes
    cboLocalizar.BoundText = ""
    'CboClassEmprObr.Text = "" 'Linha inserida em 05/06/08 - Patrícia
    FraTipo.Enabled = True
    If XGT_NomeAplic = "QUALIEST" Or _
       XGT_NomeAplic = "ADMGENERICO" Or _
       XGT_NomeAplic = "COMPRAS" Then
        FraAlmoxafidadoCentral.Enabled = True
        'FraAlmoxafidadoCentral.Visible = True
        FraControlaEstoque.Enabled = True
        'FraControlaEstoque.Visible = True
        'VERIFICA SE JA EXISTE UM ALMOXARIFADO CENTRAL
        Sql = "SELECT COUNT(*) as NAlmoxarifado FROM centroresultados WHERE cere_bl_AlmoxCentral='S'"
        SubQOpenRecordset XLO_ALMOXARIFADO, Sql, Estatico
        If XLO_ALMOXARIFADO.Fields("NAlmoxarifado").Value = 0 Then
            OptSimAlmoxarifado.Value = True
            OptSimControlaEstoque.Value = True
            FraAlmoxafidadoCentral.Enabled = False
            FraControlaEstoque.Enabled = False
        Else
            FraAlmoxafidadoCentral.Enabled = True
            FraControlaEstoque.Enabled = True
            OptNaoAlmoxarifado.Value = True
            OptNaoControlaEstoque.Value = True
        End If
    Else
        FraAlmoxafidadoCentral.Enabled = False
        'FraAlmoxafidadoCentral.Visible = False
        FraControlaEstoque.Enabled = False
        'FraControlaEstoque.Visible = False
    End If
    
    
    OptRateio.Value = False
    OptNaoRateio.Value = False
    OptRecEscritural.Value = False
    TDBGrid1.Enabled = False
    MskPCR.SetFocus
    TelaPCR.MousePointer = vbDefault
End Sub
Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub

Private Sub CmdVincularCC_Click()
    Dim XLO_ListaCC As ADODB.Recordset
    
    
    
    
    
    

    If Not FunVerifica_Permissao("TelaPCR", "2") Then
        Exit Sub
    End If

    TelaPCR.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanVincularCC.Enabled = True
    PanVincularCC.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanVincularCC.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    LblCentroCusto.Caption = TDBGrid1.Columns("Centro de Custo") & " - " & TDBGrid1.Columns("Descrição")
       
    'Limpa as duas listas:
    LstCCNaoVinculadas.Clear
    LstCCVinculadas.Clear
    
    'Preenche lista com contas contábeis não vinculadas ao CR:
    XGT_SQL = "SELECT plco_cd_CodReduzido, plco_tx_descContabil" & _
                " From PlanoContas Where plco_cd_CodReduzido NOT IN" & _
                " (SELECT plco_cd_CodReduzido FROM ConsFINCRContaContabil WHERE empr_cd_empresa = " & PCodEmpresa & _
                " AND cere_cd_Pcr = '" & TDBGrid1.Columns("cere_cd_Pcr") & "')" & _
                " AND plco_tx_Tipo = 'A' " & _
                " AND empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_ListaCC, XGT_SQL, Estatico
    
    'subCarregaVetorSemGrid XGT_SQL, campos, XFV_CONTASCONTABEISDISPONIVEIS
        
    
    If XLO_ListaCC.RecordCount > 0 Then
        XLO_ListaCC.MoveFirst
        Do While Not XLO_ListaCC.EOF
            LstCCNaoVinculadas.AddItem XLO_ListaCC!plco_cd_CodReduzido & " - " & XLO_ListaCC!plco_tx_descContabil
            XLO_ListaCC.MoveNext
        Loop
    End If
    XLO_ListaCC.Close
    
    'Preenche lista com contas contábeis vinculadas ao CR:
    XGT_SQL = "SELECT * FROM ConsFINCRContaContabil WHERE empr_cd_empresa = " & PCodEmpresa & _
                " AND cere_cd_Pcr = '" & TDBGrid1.Columns("cere_cd_Pcr") & "'"
    SubQOpenRecordset XLO_ListaCC, XGT_SQL, Estatico
    
    If XLO_ListaCC.RecordCount > 0 Then
        XLO_ListaCC.MoveFirst
        Do While Not XLO_ListaCC.EOF
            LstCCVinculadas.AddItem XLO_ListaCC!plco_cd_CodReduzido & " - " & XLO_ListaCC!plco_tx_descContabil
            XLO_ListaCC.MoveNext
        Loop
    End If
    XLO_ListaCC.Close
        
        
    PanVincularCC.Visible = True
    
    If LstCCNaoVinculadas.ListCount = 0 Then
        CmdIncluiCC.Enabled = False
        CmdIncluiTodosCC.Enabled = False
    End If
    
    If LstCCVinculadas.ListCount = 0 Then
        CmdExcluiCC.Enabled = False
        CmdExcluiTodosCC.Enabled = False
    End If
        
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    TelaPCR.MousePointer = vbDefault
    
    
    CmdExcluiTodosCC.Enabled = False
    CmdExcluiTodosCC.Visible = False
    

End Sub







Private Sub optAnalitico_Click()
    If OptAnalitico.Value = True Then
        FraAlmoxafidadoCentral.Enabled = True
        FraControlaEstoque.Enabled = True
     End If
    
End Sub

Private Sub optSintetico_Click()
    If OptSintetico.Value = True Then
        OptNaoAlmoxarifado.Value = True
        FraAlmoxafidadoCentral.Enabled = False
      End If
End Sub


Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaPCR
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
End Sub
Private Sub Form_Activate()
    subrecarregadadosNV Adodc1, "", "cere_cd_estruturado", "", "SELECT * FROM ConsGENCentroResultado where empr_cd_empresa=" & PCodEmpresa
    Set Formulario = TelaPCR
    If Not PrimeiraVez Then
        TelaValoresGlobais "P"
    End If
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
Private Sub Form_Load()
    Set Formulario = TelaPCR
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "Telapcr"
    
    subConectarControleDados DatLinhaNegocio, "SELECT * FROM LinhaNegocio WHERE empr_cd_empresa =  " & CStr(PCodEmpresa), Estatico
    subConectarControleDadosNV DatDiretor, "SELECT funcionarios.func_cd_operador, funcionarios.func_tx_nome FROM funcionarios INNER JOIN  FuncionarioEmpresa  ON FuncionarioEmpresa.func_cd_operador =  funcionarios.func_cd_operador WHERE FuncionarioEmpresa.empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.func_tx_nome", Estatico
    subConectarControleDadosNV DatGestor, "SELECT funcionarios.func_cd_operador, funcionarios.func_tx_nome FROM funcionarios INNER JOIN  FuncionarioEmpresa  ON FuncionarioEmpresa.func_cd_operador =  funcionarios.func_cd_operador WHERE FuncionarioEmpresa.empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.func_tx_nome", Estatico
    subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " ORDER BY fili_tx_descricao", Estatico
    subConectarControleDadosNV DatContaCorrenteFF, "SELECT * FROM ContasCorrente WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " ORDER BY coco_tx_descricao ", Estatico


    DtpDataCriacao.Value = Format$(Now, "dd/MM/yyyy")
    
    xLocalDescricao = "Centro de Custo"
    'Associa um banco de dados à tabela Descontos e Acréscimos
    subCarregaDadosNV Adodc1, "", "cere_cd_estruturado", "", "SELECT * FROM ConsGENCentroResultado where empr_cd_empresa=" & PCodEmpresa
    
    If XGT_NomeAplic <> "QUALIORC" Then
       TDBGrid1.Columns("Classe").Visible = False
    End If
                     
    If XGT_NomeAplic = "QUALIEST" Or _
       XGT_NomeAplic = "ADMGENERICO" Or _
       XGT_NomeAplic = "COMPRAS" Then
        TDBGrid1.Columns("Almoxarifado Central").Visible = True
        TDBGrid1.Columns("Controla Almoxarifado").Visible = True
    Else
        TDBGrid1.Columns("Almoxarifado Central").Visible = False
        TDBGrid1.Columns("Controla Almoxarifado").Visible = False
    End If
    
    
            
    HabilitaBotoes
    
   If XGT_NomeAplic = "QUALIORC" Then
       'FraClasse.Visible = True
       FraClasse.Enabled = True
   End If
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
    subManutencaoJanelasAtivas "R", "Telapcr"
End Sub


Private Sub txtPercentualFeriasPagas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPercentualFeriasPagas_LostFocus()
    If IsNumeric(txtPercentualFeriasPagas.Text) Then
        txtPercentualFeriasPagas.Text = Format$(txtPercentualFeriasPagas.Text, "0.00")
    Else
        txtPercentualFeriasPagas.Text = ""
    End If
End Sub


Private Sub txtPercentualPIS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPercentualPIS_LostFocus()
    If IsNumeric(txtPercentualPIS.Text) Then
        txtPercentualPIS.Text = Format$(txtPercentualPIS.Text, "0.00")
    Else
        txtPercentualPIS.Text = ""
    End If
End Sub


Private Sub txtPercentualCOFINS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPercentualCOFINS_LostFocus()
    If IsNumeric(txtPercentualCofins.Text) Then
        txtPercentualCofins.Text = Format$(txtPercentualCofins.Text, "0.00")
    Else
        txtPercentualCofins.Text = ""
    End If
End Sub

