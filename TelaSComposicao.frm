VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form TelaSComposicao 
   Caption         =   "Composição de Saldos"
   ClientHeight    =   6090
   ClientLeft      =   60
   ClientTop       =   375
   ClientWidth     =   11475
   LinkTopic       =   "Form1"
   ScaleHeight     =   6090
   ScaleWidth      =   11475
   StartUpPosition =   3  'Windows Default
   Begin Threed.SSPanel PanTipo 
      Height          =   2670
      Left            =   1080
      TabIndex        =   0
      Top             =   1800
      Visible         =   0   'False
      Width           =   8985
      _Version        =   65536
      _ExtentX        =   15849
      _ExtentY        =   4710
      _StockProps     =   15
      Caption         =   " Cadastro de Item"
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
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1515
         MaxLength       =   50
         TabIndex        =   11
         Top             =   860
         Width           =   5220
      End
      Begin VB.CommandButton CmdConfirmar 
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
         Left            =   4560
         TabIndex        =   10
         Top             =   2160
         Width           =   975
      End
      Begin VB.CommandButton CmdCancelar 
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
         Left            =   5760
         TabIndex        =   9
         Top             =   2160
         Width           =   975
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
         Height          =   435
         Left            =   360
         TabIndex        =   6
         Top             =   1920
         Width           =   2865
         Begin VB.OptionButton OptAnalitico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Analítico"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   690
            TabIndex        =   8
            Top             =   120
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton OptSintetico 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Sintético"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   1785
            TabIndex        =   7
            Top             =   135
            Width           =   1005
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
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
         Height          =   615
         Left            =   360
         TabIndex        =   1
         Top             =   1200
         Width           =   6435
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&4 - Despesa"
            Height          =   255
            Index           =   3
            Left            =   4080
            TabIndex        =   5
            Top             =   240
            Width           =   1170
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&3 - Receita"
            Height          =   255
            Index           =   2
            Left            =   2640
            TabIndex        =   4
            Top             =   240
            Width           =   1320
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&2 - Passivo"
            Height          =   255
            Index           =   1
            Left            =   1320
            TabIndex        =   3
            Top             =   240
            Width           =   1200
         End
         Begin VB.OptionButton OptNatuCont 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&1 - Ativo"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Value           =   -1  'True
            Width           =   1080
         End
      End
      Begin MSMask.MaskEdBox MskCodigo 
         Height          =   285
         Left            =   1515
         TabIndex        =   12
         Top             =   465
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   7
         Mask            =   "#####-#"
         PromptChar      =   " "
      End
      Begin VB.Label LblExemplo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   270
         Left            =   4545
         TabIndex        =   15
         Top             =   510
         Width           =   2220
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
         Left            =   165
         TabIndex        =   14
         Top             =   890
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código:"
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
         Left            =   555
         TabIndex        =   13
         Top             =   495
         Width           =   825
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaSComposicao.frx":0000
      Height          =   3690
      Left            =   60
      TabIndex        =   16
      Top             =   0
      Width           =   8820
      _ExtentX        =   15558
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Estruturado"
      Columns(0).DataField=   "itpd_cd_estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "itpd_tx_descricao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   16
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "S"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue=   "Sintético"
      Columns(2).ValueItems(0).DisplayValue.vt=   8
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "A"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue=   "Analítico"
      Columns(2).ValueItems(1).DisplayValue.vt=   8
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   2
      Columns(2).Caption=   "Tipo"
      Columns(2).DataField=   "itpd_tx_tipo"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Saldos"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=4233"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4154"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=80"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=10266"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=10186"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=55313848"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=3545"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=3466"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=20"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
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
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(52)  =   "Named:id=33:Normal"
      _StyleDefs(53)  =   ":id=33,.parent=0"
      _StyleDefs(54)  =   "Named:id=34:Heading"
      _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(56)  =   ":id=34,.wraptext=-1"
      _StyleDefs(57)  =   "Named:id=35:Footing"
      _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(59)  =   "Named:id=36:Selected"
      _StyleDefs(60)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(61)  =   "Named:id=37:Caption"
      _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(63)  =   "Named:id=38:HighlightRow"
      _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=39:EvenRow"
      _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(67)  =   "Named:id=40:OddRow"
      _StyleDefs(68)  =   ":id=40,.parent=33"
      _StyleDefs(69)  =   "Named:id=41:RecordSelector"
      _StyleDefs(70)  =   ":id=41,.parent=34"
      _StyleDefs(71)  =   "Named:id=42:FilterBar"
      _StyleDefs(72)  =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaSComposicao.frx":0015
      Height          =   315
      Left            =   2925
      TabIndex        =   17
      Top             =   3750
      Visible         =   0   'False
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "itpd_cd_estruturado"
      BoundColumn     =   "itpd_cd_item"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   615
      Top             =   495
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
      Left            =   0
      TabIndex        =   18
      Top             =   4125
      Width           =   10215
      _Version        =   65536
      _ExtentX        =   18018
      _ExtentY        =   635
      _StockProps     =   15
      BackColor       =   12632256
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
         Height          =   375
         Left            =   1210
         TabIndex        =   27
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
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
         Height          =   375
         Left            =   80
         TabIndex        =   26
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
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
         Height          =   375
         Left            =   2360
         TabIndex        =   25
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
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
         Height          =   375
         Left            =   4620
         TabIndex        =   24
         Top             =   0
         Visible         =   0   'False
         Width           =   975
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
         Height          =   375
         Left            =   5640
         TabIndex        =   23
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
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
         Height          =   375
         Left            =   6780
         TabIndex        =   22
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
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
         Height          =   375
         Left            =   9060
         TabIndex        =   21
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdVinculos 
         Caption         =   "&Vínculos"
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
         Left            =   3490
         TabIndex        =   20
         Top             =   0
         Visible         =   0   'False
         Width           =   1080
      End
      Begin VB.CommandButton CmdOperacoes 
         Caption         =   "Ope&rações"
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
         Left            =   7920
         TabIndex        =   19
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Código Estruturado:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   28
      Top             =   3795
      Visible         =   0   'False
      Width           =   2670
   End
End
Attribute VB_Name = "TelaSComposicao"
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

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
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

Private Sub subHabilitaBotoes()
'    'Objetivo: Habilita os Botões da Tela
'    CmdInserir.Enabled = True
'    CmdAlterar.Enabled = True
'    CmdExcluir.Enabled = True
'    CmdOperacoes.Enabled = True
'    CmdSair.Enabled = True
'    Cmdimprimir.Enabled = True
'    CmdOrdem.Enabled = True
'    cmdVinculos.Enabled = True
'
'    'Verifica se tem Filtro Ativo
'    If ContFil = 0 Then
'       Botao_Fil.Enabled = False
'    Else
'       Botao_Fil.Enabled = True
'    End If
'
'
'    CmdInserir.Visible = False
'    CmdAlterar.Visible = False
'    CmdExcluir.Visible = False
'    Cmdimprimir.Visible = False
'    CmdOrdem.Visible = False
'    cmdVinculos.Visible = False
    
    
End Sub
Private Sub subDesabilitaBotoes()
'    'Objetivo: Desabilita os Botões da Tela
'    CmdInserir.Enabled = False
'    CmdAlterar.Enabled = False
'    CmdExcluir.Enabled = False
'    'Botao_Fil.Enabled = False
'    CmdSair.Enabled = False
'    Cmdimprimir.Enabled = False
'    CmdOrdem.Enabled = False
'    cmdVinculos.Enabled = False
    
    
End Sub

Private Sub Botao_Fil_Click()
'    Dim Fil As Integer
'    subDesabilitaBotoes
'
'    Set Formulario = TelaSComposicao
'    subTelaValoresGlobais "P"
'    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
'    subTelaValoresGlobais "G"
'
'    If Filtrou = True Then
'        Fil = ContFil
'        subContaReg Adodc1
'        'Adodc1.Refresh subrecarregadadosNVNV
'        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
'        ContFil = Fil
'    End If
'
'    subHabilitaBotoes
'
'    If FunTabelaVazia(Adodc1) Then
'       CmdAlterar.Enabled = False
'       CmdExcluir.Enabled = False
'       CmdOrdem.Enabled = False
'       CmdImprimir.Enabled = False
'    End If
'
'    TDBGrid1.SetFocus
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboLocalizar_Click(Area As Integer)
'    If Area = 2 Then
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If

End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
'    If cboLocalizar.BoundText <> "" Then
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If

End Sub


Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If cboLocalizar.BoundText <> "" Then
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If

End Sub


Private Sub CmdAlterar_Click()


'
'    TelaSComposicao.MousePointer = vbHourglass
'    PanBotoes.Enabled = False
'    PanTipo.Enabled = True
'    PanTipo.Tag = Adodc1.Recordset.Fields("itpd_cd_item")
'    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
'    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
'    PanTipo.Caption = " Alteração de Item"
'    PanTipo.Visible = True
'    LblExemplo.Caption = "(Ex.: " & TelaPAlternativos.Adodc1.Recordset.Fields("pldi_tx_mascara") & ")"
'    MskCodigo.Enabled = True
'    MskCodigo.Mask = ""
'    MskCodigo.Text = ""
'    MskCodigo.Mask = TelaPAlternativos.Adodc1.Recordset.Fields("pldi_tx_mascara")
'    MskCodigo.Text = Adodc1.Recordset.Fields("itpd_cd_estruturado")
'    MskCodigo.Enabled = False
'    TxtDescricao.Text = Adodc1.Recordset.Fields("itpd_tx_descricao")
'
'    OptNatuCont(0).Value = False
'    OptNatuCont(1).Value = False
'    OptNatuCont(2).Value = False
'    OptNatuCont(3).Value = False
'
'    If Not IsNull(Adodc1.Recordset.Fields("natu_cd_natureza")) And Not IsEmpty(Adodc1.Recordset.Fields("natu_cd_natureza")) Then
'        If CInt(Adodc1.Recordset.Fields("natu_cd_natureza")) = 1 Then
'            OptNatuCont(0).Value = True
'        ElseIf CInt(Adodc1.Recordset.Fields("natu_cd_natureza")) = 2 Then
'            OptNatuCont(1).Value = True
'        ElseIf CInt(Adodc1.Recordset.Fields("natu_cd_natureza")) = 3 Then
'            OptNatuCont(2).Value = True
'        ElseIf CInt(Adodc1.Recordset.Fields("natu_cd_natureza")) = 4 Then
'            OptNatuCont(3).Value = True
'        End If
'    Else
'        OptNatuCont(0).Value = False
'        OptNatuCont(1).Value = False
'        OptNatuCont(2).Value = False
'        OptNatuCont(3).Value = False
'    End If
'
'
'
'    If Adodc1.Recordset.Fields("itpd_tx_tipo") = "A" Then
'        OptAnalitico.Value = True
'    Else
'        OptSintetico.Value = True
'    End If
'    'FraTipo.Enabled = False
'    subDesabilitaBotoes
'    cboLocalizar.Enabled = False
'    TDBGrid1.Enabled = False
'    TxtDescricao.SetFocus
'    TelaSComposicao.MousePointer = vbDefault
End Sub
Private Sub CmdCancelar_Click()
'    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
'    PanBotoes.Enabled = True
'    PanTipo.Visible = False
'    subHabilitaBotoes
'    CmdConfirmar.Caption = "Confirmar"
'    cboLocalizar.Enabled = True
'    TDBGrid1.Enabled = True
'    TDBGrid1.SetFocus
End Sub

Private Sub CmdConfirmar_Click()
'    'Dim Sql As String
'    Dim XLI_ULTNIVEL    As Integer
'    Dim XLI_TAMNIVEL    As Integer
'    Dim XLT_TIPO        As String
'    Dim XLO_EXISTE      As Object
'    Dim XLT_NIVELSUP As String
'
'    On Error GoTo MostraErro
'
'    'Verifica se uma conta anterior já foi cadastrada
'    XLT_NIVELSUP = FunVerificaContaAnt(MskCodigo.Text)
'
'    If XLT_NIVELSUP <> "" Then
'        XGT_SQL = "SELECT * FROM ItensPDiversos WHERE itpd_cd_estruturado = '" & XLT_NIVELSUP & "' AND pldi_cd_codigo = " & str(TelaPAlternativos.Adodc1.Recordset.Fields("pldi_cd_codigo"))
'        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
'        If XLO_EXISTE.EOF Then
'           MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
'           MskCodigo.SetFocus
'           XLO_EXISTE.Close
'           Exit Sub
'        End If
'        XLO_EXISTE.Close
'    End If
'
'    'Função para verificar preenchimento dos campos obrigatórios
'    MskCodigo.PromptInclude = False
'    If MskCodigo.Text = "" Or TxtDescricao.Text = "" Then
'        MsgBox "O preenchimento dos campos Código e Descrição são obrigatórios.", vbCritical + vbOKOnly, "ATENÇÃO"
'        Exit Sub
'    End If
'    MskCodigo.PromptInclude = True
'
'
'
'    If OptNatuCont(0).Value = False And OptNatuCont(1).Value = False And OptNatuCont(2).Value = False And OptNatuCont(3).Value = False Then
'        MsgBox "A natureza é campo obrigatório", vbCritical + vbOKOnly, "ATENÇÃO"
'        Exit Sub
'    End If
'
'
'
'
'
'    If PanTipo.Tag = "I" Then
'        XGT_SQL = "SELECT * FROM ItensPDiversos WHERE itpd_cd_estruturado = '" & MskCodigo.Text & "' AND pldi_cd_codigo = " & str(TelaPAlternativos.Adodc1.Recordset.Fields("pldi_cd_codigo"))
'        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
'        If Not XLO_EXISTE.EOF Then
'            MsgBox "Este Item já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
'            MskCodigo.SetFocus
'            XLO_EXISTE.Close
'            Exit Sub
'        End If
'        XLO_EXISTE.Close
'    End If
'
'    XLI_ULTNIVEL = FunDefineUltimoNivel(MskCodigo.Text)
'    XLI_TAMNIVEL = FunTamanhoNivel(MskCodigo.Text, XLI_ULTNIVEL)
'    If OptAnalitico Then
'        XLT_TIPO = "A"
'    Else
'        XLT_TIPO = "S"
'    End If
'
'    Dim XLI_NATUREZA As Integer
'
'    If (OptNatuCont(0).Value = True) Then
'        XLI_NATUREZA = 1
'    ElseIf (OptNatuCont(1).Value = True) Then
'        XLI_NATUREZA = 2
'    ElseIf (OptNatuCont(2).Value = True) Then
'        XLI_NATUREZA = 3
'    ElseIf (OptNatuCont(3).Value = True) Then
'        XLI_NATUREZA = 4
'    End If
'
'    Conexao.BeginTrans
'    If PanTipo.Tag = "I" Then
'        XGT_SQL = "INSERT INTO ItensPDiversos (pldi_cd_codigo, itpd_cd_estruturado, " & _
'                  "itpd_tx_descricao, natu_cd_natureza, itpd_cd_ultnivel, itpd_tx_tipo, itpd_nr_TamNivel, itpd_cd_estrutsm) " & _
'                  "VALUES (" & str(TelaPAlternativos.Adodc1.Recordset.Fields("pldi_cd_codigo")) & _
'                  ",'" & MskCodigo.Text & "','" & FunNulo(TxtDescricao.Text) & "','" & XLI_NATUREZA & "'," & _
'                  str(XLI_ULTNIVEL) & ",'" & XLT_TIPO & "', " & XLI_TAMNIVEL & ", '" & LTrim(RTrim(Replace(Replace(MskCodigo.Text, ".", ""), " ", ""))) & "')"
'        Conexao.Execute XGT_SQL
'    Else    'Alteração
'        XGT_SQL = "UPDATE ItensPDiversos " & _
'                  "SET itpd_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "', " & _
'                  "natu_cd_natureza = '" & XLI_NATUREZA & "', " & _
'                  "itpd_cd_estrutsm = '" & LTrim(RTrim(Replace(Replace(MskCodigo.Text, ".", ""), " ", ""))) & "', " & _
'                  "itpd_tx_tipo = '" & XLT_TIPO & "'" & _
'                  " WHERE itpd_cd_item = " & PanTipo.Tag
'        Conexao.Execute XGT_SQL
'    End If
'    Conexao.CommitTrans
'    PanTipo.Visible = False
'    PanTipo.Enabled = False
'    PanBotoes.Enabled = True
'    subHabilitaBotoes
'
'    cboLocalizar.Enabled = True
'    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
'    'Adodc1.Refresh TestesubrecarregadadosNV
'    If PanTipo.Tag <> "I" Then
'        cboLocalizar.BoundText = PanTipo.Tag
'        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    End If
'    TDBGrid1.Enabled = True
'    TDBGrid1.SetFocus
'    Exit Sub
'
'MostraErro:
'
'   ' Enumera a coleção de erros e apresenta
'   ' as propriedades de cada erro ocorrido
'   For Each errLoop In Conexao.Errors
'      StrError = "Error #" & errLoop.Number & vbCr & _
'         "   " & errLoop.Description & vbCr & _
'         "   (Source: " & errLoop.Source & ")" & vbCr & _
'         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
'         "   (NativeError: " & errLoop.NativeError & ")" & vbCr
'
'   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
'   Next
'
'   Resume Next

    
End Sub

Private Sub CmdImprimir_Click()
'    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Composição de Planos Alternativos")
'
''    TelaSComposicao.MousePointer = vbHourglass
''
''    Dim GuardaY As Single
''    Dim LargPapel As Single, AltPapel As Single, AreaImpressao As Single
''    Dim TitRel As String
''    Dim RecebeCampo As Variant
''    Dim GuardaX As Single, GuardaYInicial As Single
''    Dim QuebraY As Single
''    Dim ImprimirLinha As Boolean
''
''    If MsgBox("Confirma emissão dos dados apresentados na tela para impressora?", vbQuestion + vbOKCancel, "ATENÇÃO") = vbCancel Then Exit Sub
''
''    TitRel = TelaSComposicao.Caption
''
''    Printer.ScaleMode = 7  'vbCentimeters
''
''    Printer.Orientation = 1  'Landscape
''    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
''    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
''
''    Rodape 2, AltPapel, TitRel
''    Cabecalho_Listagem_Relatorio TitRel
''    GuardaY = Printer.CurrentY
''    GuardaYInicial = Printer.CurrentY
''
''    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
''
'''****************************
''' Dados mantidos como exemplo
'''****************************
''    subImprimeLinha 2, 20, 6
''    GuardaY = Printer.CurrentY + 0.1
''    subImprimeTexto "CÓDIGO ESTRUTURADO", 3, GuardaY, 10, "Arial", True, False
''    subImprimeTexto "DESCRIÇÃO", 9, GuardaY, 10, "Arial", True, False
''    subImprimeLinha 2, 20, 6
''    GuardaY = Printer.CurrentY + 0.1
''    Printer.CurrentY = Printer.CurrentY + 0.1
''    Printer.Print ""
''
''    If Not (Adodc1.Recordset.EOF And Adodc1.Recordset.BOF) Then
''        Adodc1.Recordset.MoveFirst
''        ImprimirLinha = False
''        While Not Adodc1.Recordset.EOF
''             If Printer.CurrentY >= (AreaImpressao - 0.7) Then
''                Printer.NewPage
''                Rodape 2, AltPapel, TitRel
''                Cabecalho_Listagem_Relatorio (TitRel)
''
''                subImprimeLinha 2, 20, 6
''                GuardaY = Printer.CurrentY + 0.1
''                subImprimeTexto "CÓDIGO ESTRUTURADO", 3, GuardaY, 10, "Arial", True, False
''                subImprimeTexto "DESCRIÇÃO", 9, GuardaY, 10, "Arial", True, False
''                subImprimeLinha 2, 20, 6
''                Printer.CurrentY = Printer.CurrentY + 0.1
''                Printer.Print ""
''            End If
''
''            If ImprimirLinha Then
''                subImprimeLinha 2, 20, 6
''                Printer.CurrentY = Printer.CurrentY + 0.1
''            End If
''
''            GuardaY = Printer.CurrentY
''            RecebeCampo = Adodc1.Recordset.Fields("itpd_cd_estruturado")
''            subQuebraTexto funNulo(RecebeCampo), 3, 8.8, 10, "Arial", False, False
''            QuebraY = Printer.CurrentY
''
''            Printer.CurrentY = GuardaY
''            RecebeCampo = Adodc1.Recordset.Fields("itpd_tx_descricao")
''            subQuebraTexto funNulo(RecebeCampo), 9, 11, 10, "Arial", False, False
''            If QuebraY < Printer.CurrentY Then
''                QuebraY = Printer.CurrentY
''            End If
''            Printer.CurrentY = Printer.CurrentY + 0.1
''            Adodc1.Recordset.MoveNext
''        Wend
''        Adodc1.Recordset.MoveFirst
''    Else
''        Printer.Print ""
''    End If
''    Printer.EndDoc
''    TelaSComposicao.MousePointer = vbDefault
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub


Private Sub CmdSair_Click()
'    MdiPrincipal.BarraStatus.Panels(3).Text = ""
'    MdiPrincipal.BarraStatus.Panels(1).Text = ""
'    MdiPrincipal.MousePointer = vbDefault
'    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
'    subDesabilitaBotoes
'
'    Set Formulario = TelaSComposicao
'    subTelaValoresGlobais "P"
'    TelaOrdem.Show 1
'    subTelaValoresGlobais "G"
'    subHabilitaBotoes
'
'    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
'    cboLocalizar.ListField = xLocalCampo
'    cboLocalizar.Text = ""
'
'    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
    
'    If CmdExcluir.Caption = "&Excluir" Then
'        'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
'    End If
'
'    Dim opcao As Integer
'    Dim Houve_Erro As Integer
'
'    Houve_Erro = False
'
'    subDesabilitaBotoes
'
'    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
'
'    If opcao = 1 Then  'Confirma exclusão
'       On Error GoTo RotuloErro
'       Conexao.BeginTrans
'       Conexao.Execute "DELETE FROM ItensPDiversos WHERE itpd_cd_item = " & str(Adodc1.Recordset.Fields("itpd_cd_item"))
'       Conexao.CommitTrans
'       If Houve_Erro = False Then
'          subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
'          Quantid = Quantid - 1
'          MdiPrincipal.BarraStatus.Panels(3).Text = str(Quantid) + "/" + str(Quantid)
'          If ContFil <> 0 Then
'             subContaReg Adodc1
'          End If
'       End If
'
'       subHabilitaBotoes
'
'       If FunTabelaVazia(Adodc1) = True Then
'          CmdAlterar.Enabled = False
'          CmdExcluir.Enabled = False
'          CmdImprimir.Enabled = False
'          CmdOrdem.Enabled = False
'       End If
'
'    Else
'       subHabilitaBotoes
'    End If
'
'    cboLocalizar.Text = ""
'    TDBGrid1.SetFocus
'    TDBGrid1.Col = 0
'
'    Exit Sub
'
'RotuloErro:
'   ' Enumera a coleção de erros e apresenta
'   ' as propriedades de cada erro ocorrido
''   For Each errLoop In Conexao.Errors
''      StrError = "Error #" & errLoop.Number & vbCr & _
''         "   " & errLoop.Description & vbCr & _
''         "   (Source: " & errLoop.Source & ")" & vbCr & _
''         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
''         "   (NativeError: " & errLoop.NativeError & ")" & vbCr
''
''   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
''   Next
'
'   MsgBox "O Plano Alternativo não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
'   Houve_Erro = True
'   Resume Next
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If CmdInserir.Caption = "&Gravar" Then
'       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
'    Else
'       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
'    End If
End Sub

Private Sub CmdInserir_Click()
'    TelaSComposicao.MousePointer = vbHourglass
'    PanBotoes.Enabled = False
'    PanTipo.Enabled = True
'    PanTipo.Tag = "I"
'    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
'    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
'    PanTipo.Caption = " Inserção de Item"
'    PanTipo.Visible = True
'    LblExemplo.Caption = "(Ex.: " & TelaPAlternativos.Adodc1.Recordset.Fields("pldi_tx_mascara") & ")"
'    MskCodigo.Mask = ""
'    MskCodigo.Text = ""
'    MskCodigo.Mask = TelaPAlternativos.Adodc1.Recordset.Fields("pldi_tx_mascara")
'    MskCodigo.Enabled = True
'    TxtDescricao.Text = ""
'
'    FraTipo.Enabled = True
'    subDesabilitaBotoes
'    cboLocalizar.BoundText = ""
'    cboLocalizar.Enabled = False
'    TDBGrid1.Enabled = False
'    MskCodigo.SetFocus
'    TelaSComposicao.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If CmdInserir.Caption = "&Gravar" Then
'       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
'    Else
'       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
'    End If
End Sub

Private Sub cmdVinculos_Click()
'   If Adodc1.Recordset.Fields("itpd_cd_ultnivel") <> TelaPAlternativos.Adodc1.Recordset.Fields("pldi_nr_nivel") Then
'        MsgBox "O vínculo só pode ser feito no último nível.", vbCritical + vbOKOnly, "CUIDADO"
'        Exit Sub
'    End If
'    TelaPAvinculos.Show
End Sub

Private Sub CmdOperacoes_Click()
'    Dim campoSintetico As String
'    campoSintetico = Adodc1.Recordset.Fields("itpd_tx_tipo")
'    ' ***************** Permitido apenas para contas sinteticas ********************
'    If campoSintetico = "S" Then
'        TelaPOperacoes.TxtTituloCodigo.Text = Adodc1.Recordset.Fields("itpd_cd_estruturado")
'        TelaPOperacoes.TxtTituloDescricao = Adodc1.Recordset.Fields("itpd_tx_descricao")
'        TelaPOperacoes.SubEnviaCodigo Adodc1.Recordset.Fields("itpd_cd_estruturado"), Adodc1.Recordset.Fields("itpd_cd_item")
'    Else
'        MsgBox "Apenas contas Sintéticas podem efetuar operações", vbCritical + vbOKOnly, "Atenção"
'    End If
End Sub

Private Sub TDBGrid1_DblClick()
'    If Adodc1.Recordset.RecordCount <> 0 Then
'        CmdAlterar_Click
'    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
'    cboLocalizar.Text = ""
'    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
'        Set Formulario = TelaSComposicao
'        subTelaValoresGlobais "P"
'        FunExecutaFiltro Adodc1, Formulario, x
'        subTelaValoresGlobais "G"
'    End If
'
'    subHabilitaBotoes
'
'    If FunTabelaVazia(Adodc1) = True Then
'       CmdAlterar.Enabled = False
'       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
'       CmdImprimir.Enabled = False
'       CmdOrdem.Enabled = False
'    End If
   
End Sub

Private Sub Form_Activate()
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Dim XLI_TOTALCONTASVINCULADAS As Double
    Dim ResItensPDiversos As New ADODB.Recordset
    Dim cd_codigo As Integer
    Dim plano As String
    Dim sqlString As String
    Dim tipoAlternativo As String
    tipoAlternativo = "A"
    
    Set Formulario = TelaSComposicao
    
    Call subAjustaTelaLoc
    plano = TelaSaldoAnual.Adodc1.Recordset.Fields("saco_tx_plano_descricao")
    Dim output() As String
    output = Split(plano, " ")
    cd_codigo = output(0)
        
        
    subManutencaoJanelasAtivas "I", "TelaSComposicao"

    sqlString = "SELECT * FROM ConsORCItensPlanoAlternativo WHERE itpd_tx_tipo = '" & tipoAlternativo & "' and pldi_cd_codigo = " & cd_codigo
    subCarregaDadosNV Adodc1, "", "itpd_cd_estruturado", "", sqlString
  
    subHabilitaBotoes

    filtra_especial = True

    subTelaValoresGlobais "G"
    PrimeiraVez = True

    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOperacoes.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
       cmdVinculos.Enabled = False
    End If
    
    
    TelaSComposicao.Caption = "Composiçãode Saldo de: " & plano

    Set Formulario = TelaSComposicao
    If Not PrimeiraVez Then
        subTelaValoresGlobais "P"
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaSComposicao"
    Unload Me
End Sub




