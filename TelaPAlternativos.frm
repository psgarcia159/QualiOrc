VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form TelaPAlternativos 
   Caption         =   "Planos Alternativos"
   ClientHeight    =   4605
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4605
   ScaleWidth      =   10350
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanTipo 
      Height          =   1800
      Left            =   1035
      TabIndex        =   9
      Top             =   1125
      Visible         =   0   'False
      Width           =   6960
      _Version        =   65536
      _ExtentX        =   12277
      _ExtentY        =   3175
      _StockProps     =   15
      Caption         =   " Cadastro de Planos Alternativos"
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
      Begin VB.TextBox TxtMascara 
         Height          =   285
         Left            =   1590
         MaxLength       =   15
         TabIndex        =   11
         Top             =   802
         Width           =   2955
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   285
         Left            =   1590
         MaxLength       =   50
         TabIndex        =   10
         Top             =   405
         Width           =   5220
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
         Left            =   5775
         TabIndex        =   14
         Top             =   1260
         Width           =   975
      End
      Begin MSMask.MaskEdBox MskNivel 
         Height          =   300
         Left            =   1590
         TabIndex        =   12
         Top             =   1200
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   2
         Mask            =   "99"
         PromptChar      =   " "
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
         Left            =   4635
         TabIndex        =   13
         Top             =   1260
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Máscara:"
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
         Left            =   585
         TabIndex        =   17
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nome do Plano:"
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
         Left            =   135
         TabIndex        =   16
         Top             =   435
         Width           =   1425
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nível:"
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
         Left            =   735
         TabIndex        =   15
         Top             =   1260
         Width           =   825
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaPAlternativos.frx":0000
      Height          =   3690
      Left            =   45
      TabIndex        =   20
      Top             =   15
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Nome do Plano"
      Columns(0).DataField=   "pldi_tx_descricao"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Máscara"
      Columns(1).DataField=   "pldi_tx_mascara"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Nível"
      Columns(2).DataField=   "pldi_nr_nivel"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   3
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=3"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=9022"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=8943"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=49"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=7250"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=7170"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=8384696"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1614"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1535"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=56554156"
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
      _StyleDefs(48)  =   "Named:id=33:Normal"
      _StyleDefs(49)  =   ":id=33,.parent=0"
      _StyleDefs(50)  =   "Named:id=34:Heading"
      _StyleDefs(51)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(52)  =   ":id=34,.wraptext=-1"
      _StyleDefs(53)  =   "Named:id=35:Footing"
      _StyleDefs(54)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(55)  =   "Named:id=36:Selected"
      _StyleDefs(56)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(57)  =   "Named:id=37:Caption"
      _StyleDefs(58)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(59)  =   "Named:id=38:HighlightRow"
      _StyleDefs(60)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(61)  =   "Named:id=39:EvenRow"
      _StyleDefs(62)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(63)  =   "Named:id=40:OddRow"
      _StyleDefs(64)  =   ":id=40,.parent=33"
      _StyleDefs(65)  =   "Named:id=41:RecordSelector"
      _StyleDefs(66)  =   ":id=41,.parent=34"
      _StyleDefs(67)  =   "Named:id=42:FilterBar"
      _StyleDefs(68)  =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaPAlternativos.frx":0015
      Height          =   315
      Left            =   2925
      TabIndex        =   19
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "pldi_tx_descricao"
      BoundColumn     =   "pldi_cd_codigo"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   615
      Top             =   510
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
      TabIndex        =   8
      Top             =   4140
      Width           =   10095
      _Version        =   65536
      _ExtentX        =   17806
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
         Left            =   9000
         TabIndex        =   21
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton cmdComposicao 
         Caption         =   "Co&mposição"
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
         Left            =   3330
         TabIndex        =   3
         Top             =   15
         Width           =   1185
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
         Left            =   7860
         TabIndex        =   7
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
         Left            =   6765
         TabIndex        =   6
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
         Left            =   5675
         TabIndex        =   5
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
         Left            =   4585
         TabIndex        =   4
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
         Left            =   2240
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
         Left            =   60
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
         Left            =   1150
         TabIndex        =   1
         Top             =   15
         Width           =   1020
      End
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Nome do Plano:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   18
      Top             =   3810
      Width           =   2670
   End
End
Attribute VB_Name = "TelaPAlternativos"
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
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True
    cmdComposicao.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    cmdComposicao.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    subDesabilitaBotoes
    
    Set Formulario = TelaPAlternativos
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        'Adodc1.Refresh TestesubrecarregadadosNV
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If

    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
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


Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub


Private Sub CmdAlterar_Click()
    TelaPAlternativos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = Adodc1.Recordset.Fields("pldi_cd_codigo")
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Alteração de Plano Alternativo"
    PanTipo.Visible = True
    MskNivel.Text = Format(Adodc1.Recordset.Fields("pldi_nr_nivel"), "00")
    TxtDescricao.Text = Adodc1.Recordset.Fields("pldi_tx_descricao")
    TxtMascara.Text = Adodc1.Recordset.Fields("pldi_tx_mascara")
    'Desabilitar máscara se já houver cadastrado algum item
    Dim ResExiste As Object
    SubQOpenRecordset ResExiste, "SELECT * FROM ItensPDiversos WHERE pldi_cd_codigo = " & Adodc1.Recordset.Fields("pldi_cd_codigo"), Dinamico
    If Not ResExiste.EOF Then
        TxtMascara.Enabled = False
    Else
        TxtMascara.Enabled = True
    End If
    ResExiste.Close
    
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    TxtDescricao.SetFocus
    TelaPAlternativos.MousePointer = vbDefault
End Sub
Private Sub cmdCancelar_Click()
    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    subHabilitaBotoes
    CmdConfirmar.Caption = "Confirmar"
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub cmdComposicao_Click()
    TelaPAlternativos.MousePointer = vbHourglass
    TelaPAcomposicao.Show
    If FunLocalizaJanelasAtivas("TelaPAcomposicao") <> -1 Then
        TelaPAcomposicao.SetFocus
    End If
    TelaPAlternativos.MousePointer = vbDefault

End Sub

Private Sub CmdConfirmar_Click()
    Dim Sql As String
    Dim ResExiste As New ADODB.Recordset
    Dim ResItensPDiversos As New ADODB.Recordset
    Dim ResRelacaoPlanos As New ADODB.Recordset
    Dim ResItensPDiversosOriginal As New ADODB.Recordset
    
    Dim ResPlanosDiversos As New ADODB.Recordset
    Dim ResPlanosDiversos_Copia As New ADODB.Recordset
    Dim ResResItensPlanosItens As New ADODB.Recordset
    Dim ResResItensPDiversos As New ADODB.Recordset
    Dim sNovoPlano As Integer
    Dim sNovoItemPlano As Integer
    Dim sPlanoAtual As Integer
    Dim sItenPlanoAtual As Integer
    

    
    'On Error GoTo MostraErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    
    If TxtDescricao.Text = "" Or TxtMascara.Text = "" Or MskNivel.Text = "" Then
        MsgBox "Todos os campos devem ser preenchidos.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    

    SubQOpenRecordset ResExiste, "SELECT count(pldi_cd_codigo) as Registros FROM PlanosDiversos WHERE pldi_tx_descricao = '" & TxtDescricao.Text & "'", Dinamico
    If (PanTipo.Tag = "I" And ResExiste!Registros > 0) Or (PanTipo.Tag <> "I" And ResExiste!Registros > 1) Then
        MsgBox "Este Plano Alternativo já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
        TxtDescricao.SetFocus
        ResExiste.Close
        Exit Sub
    End If
    ResExiste.Close
    
    
    
    
    If PanTipo.Caption <> "Copia de Plano Alternativo" Then
            Conexao.BeginTrans
             If PanTipo.Tag = "I" Then
                 Sql = "INSERT INTO PlanosDiversos (pldi_tx_descricao, pldi_tx_mascara, pldi_nr_nivel,empr_cd_empresa) " & _
                       "VALUES ('" & FunNulo(TxtDescricao.Text) & "','" & FunNulo(TxtMascara.Text) & "'," & MskNivel.Text & ", " & PCodEmpresa & ")"
                       Conexao.Execute Sql
            
                 MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
             Else    'Alteração
             
                 Sql = "UPDATE PlanosDiversos " & _
                               "SET pldi_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "'," & _
                                  " pldi_tx_mascara = '" & FunNulo(TxtMascara.Text) & "'," & _
                                  " pldi_nr_nivel = " & MskNivel.Text & _
                              " WHERE pldi_cd_codigo = '" & PanTipo.Tag & "'"
                 Conexao.Execute Sql
             End If
             Conexao.CommitTrans
    Else
            '-----------------Código para realizar cópia-----------------------02/08/10
        
            'Inclusão da Copia do Plano Alternativo
            'Verfifica se Já existe Plano Alternativo com a descrição insformada
            SubQOpenRecordset ResExiste, "SELECT * FROM PlanosDiversos WHERE pldi_tx_descricao = '" & TxtDescricao.Text & "' and empr_cd_empresa =" & PCodEmpresa, Dinamico
            If Not ResExiste.EOF Then
                MsgBox "Este Plano Alternativo já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
                ResExiste.Close
                Set ResExiste = Nothing
            Else
                SubQOpenRecordset ResPlanosDiversos, "SELECT * from ConsORCItensPlanoAlternativo WHERE pldi_cd_codigo= " & Adodc1.Recordset.Fields("pldi_cd_codigo") & " ORDER BY pldi_cd_codigo, itpd_cd_estruturado", Dinamico
                'SubQOpenRecordset ResResItensPlanosItens, "select * from spORC_PlanosDivItensPlanoDiv where pldi_cd_codigo = " & Adodc1.Recordset.Fields("pldi_cd_codigo") & " and empr_cd_empresa = " & PCodEmpresa, Dinamico
                If Not ResPlanosDiversos.EOF Then
                    ResPlanosDiversos.MoveFirst
                    While Not ResPlanosDiversos.EOF
                    
                            If (sPlanoAtual <> ResPlanosDiversos!pldi_cd_codigo) Then
                                    'Grava a Cópia do Plano de Contas Alternativo
                                    Sql = "INSERT INTO PlanosDiversos (pldi_tx_descricao, pldi_nr_nivel, pldi_tx_mascara, empr_cd_empresa)"
                                    Sql = Sql & "VALUES (' " & FunNulo(TxtDescricao.Text) & " ', " & MskNivel.Text & ", '" & FunNulo(TxtMascara.Text) & "', " & PCodEmpresa & ")"
                                    Conexao.Execute (Sql)
                                    SubQOpenRecordset ResPlanosDiversos_Copia, "select max(pldi_cd_codigo) as NovoPlanoA from PlanosDiversos where empr_cd_empresa = " & PCodEmpresa, Dinamico
                                    sNovoPlano = ResPlanosDiversos_Copia!NovoPlanoA
                                    ResPlanosDiversos_Copia.Close
                                    Set ResPlanosDiversos_Copia = Nothing
                            End If
                            If (sItenPlanoAtual <> ResPlanosDiversos!itpd_cd_item) Then
                                If Not IsNull(ResPlanosDiversos!itpd_cd_item) Then
                                        Sql = "INSERT INTO ItensPDiversos (pldi_cd_codigo, itpd_cd_estruturado, itpd_tx_descricao, itpd_cd_ultnivel, itpd_tx_tipo, itpd_nr_TamNivel, itpd_cd_EstrutSM, itpd_tx_classificacao, itpd_bl_BaseCaixa, itpd_bl_CompoeSldAnterior, natu_cd_Natureza)"
                                        Sql = Sql & " VALUES (" & sNovoPlano & ", '" & ResPlanosDiversos!itpd_cd_estruturado & "', '" & ResPlanosDiversos!itpd_tx_descricao & "'"
                                        
                                        If IsNull(ResPlanosDiversos!itpd_cd_ultnivel) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", " & (ResPlanosDiversos!itpd_cd_ultnivel)
                                        End If
                                        
                                        If IsNull(ResPlanosDiversos!itpd_tx_tipo) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", '" & ResPlanosDiversos!itpd_tx_tipo & "'"
                                        End If
                
                                        If IsNull(ResPlanosDiversos!itpd_nr_TamNivel) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", " & ResPlanosDiversos!itpd_nr_TamNivel
                                        End If
                
                
                                        If IsNull(ResPlanosDiversos!itpd_cd_EstrutSM) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", '" & ResPlanosDiversos!itpd_cd_EstrutSM & "'"
                                        End If
                
                                        If IsNull(ResPlanosDiversos!itpd_tx_classificacao) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", '" & ResPlanosDiversos!itpd_tx_classificacao & "'"
                                        End If
                
                                        If IsNull(ResPlanosDiversos!itpd_bl_BaseCaixa) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", '" & ResPlanosDiversos!itpd_bl_BaseCaixa & "'"
                                        End If
                
                                        If IsNull(ResPlanosDiversos!itpd_bl_CompoeSldAnterior) Then
                                            Sql = Sql & ", " & "NULL"
                                        Else
                                            Sql = Sql & ", '" & ResPlanosDiversos!itpd_bl_CompoeSldAnterior & "'"
                                        End If
                
                                        If IsNull(ResPlanosDiversos!natu_cd_Natureza) Then
                                            Sql = Sql & ", " & "NULL" & ")"
                                        Else
                                            Sql = Sql & ", " & ResPlanosDiversos!natu_cd_Natureza & ")"
                                        End If
                                        
                                        Conexao.Execute (Sql)
                                        
                                        SubQOpenRecordset ResPlanosDiversos_Copia, "select max(itpd_cd_item) as NovoItenPlanoA from ItensPDiversos", Dinamico
                                        sNovoItemPlano = ResPlanosDiversos_Copia!NovoItenPlanoA
                                        ResPlanosDiversos_Copia.Close
                                        
                                        Sql = "INSERT INTO RelacaoPlanos (plco_cd_conta, pldi_cd_codigo, itpd_cd_item)" & _
                                              "SELECT plco_cd_Conta, " & sNovoPlano & ", " & sNovoItemPlano & " FROM RelacaoPlanos WHERE pldi_cd_codigo = " & ResPlanosDiversos!pldi_cd_codigo & " AND itpd_cd_item = " & ResPlanosDiversos!itpd_cd_item
                                              
                                         Conexao.Execute (Sql)
                                
                                End If
                            End If
                            'Se existir composição de contas, entao grava o item da cópia do Plano de Contas Alternativo
                            
'                            SubQOpenRecordset ResPlanosDiversos_Copia, "select max(itpd_cd_item) as NovoItenPlanoA from ItensPDiversos", Dinamico
'                            sNovoItemPlano = ResPlanosDiversos_Copia!NovoItenPlanoA
'                            ResPlanosDiversos_Copia.Close
'                            Set ResPlanosDiversos_Copia = Nothing
'
'                                'Se existir conta vinculada ao Iten do Plano de Contas copiado, então copia as vinculações
'                                If Not IsNull(ResPlanosDiversos!plco_cd_conta) Then
'                                        Sql = "INSERT INTO RelacaoPlanos (plco_cd_Conta, pldi_cd_codigo, itpd_cd_item)"
'                                        Sql = Sql & " VALUES ('" & ResPlanosDiversos!plco_cd_conta & "', " & sNovoPlano & ", " & sNovoItemPlano & " )"
'                                        Conexao.Execute (Sql)
'                                End If

                            sPlanoAtual = ResPlanosDiversos!pldi_cd_codigo
                            sItenPlanoAtual = ResPlanosDiversos!itpd_cd_item
                            ResPlanosDiversos.MoveNext
                    Wend
                End If
            End If
            '--------------------------------------------------------------------------
    
    End If
        PanTipo.Visible = False
        PanTipo.Enabled = False
        PanBotoes.Enabled = True
        subHabilitaBotoes
        
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        'Adodc1.Refresh TestesubrecarregadadosNV
        If PanTipo.Tag <> "I" Then
            cboLocalizar.BoundText = PanTipo.Tag
            Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
        TDBGrid1.Enabled = True
        TDBGrid1.SetFocus
    Exit Sub
    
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

Private Sub CmdCopiar_Click()

PanTipo.Caption = "Copia de Plano Alternativo"
TelaPAlternativos.MousePointer = vbHourglass
PanBotoes.Enabled = False
PanTipo.Enabled = True
PanTipo.Tag = "I"
PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
PanTipo.Visible = True
MskNivel.Text = Str(TDBGrid1.Columns("Nível").Value)
TxtDescricao.Text = TDBGrid1.Columns("Nome do Plano").Value
TxtMascara.Text = TDBGrid1.Columns("Máscara").Value
TxtMascara.Enabled = True
subDesabilitaBotoes
cboLocalizar.BoundText = ""
TDBGrid1.Enabled = False
TxtDescricao.SetFocus
TelaPAlternativos.MousePointer = vbDefault

End Sub

Private Sub cmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Planos Alternativos")

'    TelaPAlternativos.MousePointer = vbHourglass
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
'    TitRel = "Listagem de Planos Alternativos"
'
'    Printer.ScaleMode = 7  'vbCentimeters
'
'    Printer.Orientation = 1  'Landscape
'    LargPapel = Printer.Width / 567   'Convertendo Twips para Cms
'    AltPapel = Printer.Height / 567   'Convertendo Twips para Cms
'
'    Rodape 2, AltPapel, TitRel
'    Cabecalho_Listagem_Relatorio TitRel
'    GuardaY = Printer.CurrentY
'    GuardaYInicial = Printer.CurrentY
'
'    AreaImpressao = AltPapel - AltRodape      ' Variável setada em Rodape()
'
''****************************
'' Dados mantidos como exemplo
''****************************
'    subImprimeLinha 2, 20, 6
'    GuardaY = Printer.CurrentY + 0.1
'    subImprimeTexto "NOME DO PLANO", 3, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "MÁSCARA", 11, GuardaY, 9, "Arial", True, False
'    subImprimeTexto "NÍVEL", 16, GuardaY, 9, "Arial", True, False
'    subImprimeLinha 2, 20, 6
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
'                Rodape 2, AltPapel, TitRel
'                Cabecalho_Listagem_Relatorio (TitRel)
'
'                subImprimeLinha 2, 20, 6
'                GuardaY = Printer.CurrentY + 0.1
'                subImprimeTexto "NOME DO PLANO", 3, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "MÁSCARA", 11, GuardaY, 9, "Arial", True, False
'                subImprimeTexto "NÍVEL", 16, GuardaY, 9, "Arial", True, False
'                subImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'                Printer.Print ""
'            End If
'
'            If ImprimirLinha Then
'                subImprimeLinha 2, 20, 6
'                Printer.CurrentY = Printer.CurrentY + 0.1
'            End If
'
'            GuardaY = Printer.CurrentY
'            RecebeCampo = Adodc1.Recordset.Fields("pldi_tx_descricao")
'            subQuebraTexto funNulo(RecebeCampo), 3, 7.8, 10, "Arial", False, False
'            QuebraY = Printer.CurrentY
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("pldi_tx_mascara")
'            subQuebraTexto funNulo(RecebeCampo), 11, 4.8, 10, "Arial", False, False
'            If QuebraY < Printer.CurrentY Then
'                QuebraY = Printer.CurrentY
'            End If
'
'            Printer.CurrentY = GuardaY
'            RecebeCampo = Adodc1.Recordset.Fields("pldi_nr_nivel")
'            subQuebraTexto funNulo(RecebeCampo), 16, 4, 10, "Arial", False, False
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
'    TelaPAlternativos.MousePointer = vbDefault
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub


Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    
    Set Formulario = TelaPAlternativos
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
    
    If CmdExcluir.Caption = "&Excluir" Then
        'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
    End If

    Dim opcao As Integer
    Dim Houve_Erro As Integer

    Houve_Erro = False
    
    subDesabilitaBotoes
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    
    If opcao = 1 Then  'Confirma exclusão
       On Error GoTo RotuloErro
       Conexao.BeginTrans
       Conexao.Execute "DELETE FROM PlanosDiversos WHERE pldi_cd_codigo = " & Adodc1.Recordset.Fields("pldi_cd_codigo")
       Conexao.CommitTrans
       If Houve_Erro = False Then
          subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
          'Quantid = Quantid - 1
          'MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
          MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
          If ContFil <> 0 Then
             subContaReg Adodc1
          End If
       End If
       
       subHabilitaBotoes
       
       If FunTabelaVazia(Adodc1) = True Then
          CmdAlterar.Enabled = False
          CmdExcluir.Enabled = False
          CmdImprimir.Enabled = False
          CmdOrdem.Enabled = False
       End If
       
    Else
       subHabilitaBotoes
    End If
       
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
'   For Each errLoop In Conexao.Errors
'      StrError = "Error #" & errLoop.Number & vbCr & _
'         "   " & errLoop.Description & vbCr & _
'         "   (Source: " & errLoop.Source & ")" & vbCr & _
'         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
'         "   (NativeError: " & errLoop.NativeError & ")" & vbCr
'
'   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
'   Next

   MsgBox "O Plano Alternativo não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
   Houve_Erro = True
   Resume Next
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub CmdInserir_Click()
    TelaPAlternativos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "I"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Inserção de Plano Alternativo"
    PanTipo.Visible = True
    MskNivel.Text = "  "
    TxtDescricao.Text = ""
    TxtMascara.Text = ""
    TxtMascara.Enabled = True
    subDesabilitaBotoes
    cboLocalizar.BoundText = ""
    TDBGrid1.Enabled = False
    TxtDescricao.SetFocus
    TelaPAlternativos.MousePointer = vbDefault
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub

Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaPAlternativos
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, X
        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
    Set Formulario = TelaPAlternativos
    If Not PrimeiraVez Then
        subTelaValoresGlobais "P"
    End If
    
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Set Formulario = TelaPAlternativos
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaPAlternativos"
    'Associa um banco de dados à tabela Descontos e Acréscimos
    subCarregaDadosNV Adodc1, "", "pldi_tx_descricao", "", "SELECT * FROM PlanosDiversos where empr_cd_empresa=" & PCodEmpresa
    
    subHabilitaBotoes
    
    filtra_especial = True
    
    subTelaValoresGlobais "G"
    PrimeiraVez = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
       cmdComposicao.Enabled = False
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaPAlternativos"
End Sub


