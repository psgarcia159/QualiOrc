VERSION 5.00
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form TelaOrcamento 
   Caption         =   "Orçamentos"
   ClientHeight    =   4545
   ClientLeft      =   1290
   ClientTop       =   1995
   ClientWidth     =   8970
   Icon            =   "TelaOrcamento.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8970
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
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
      Bindings        =   "TelaOrcamento.frx":0442
      Height          =   4020
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   7091
      _LayoutType     =   4
      _RowHeight      =   18
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "ANO"
      Columns(0).DataField=   "orca_nr_ano"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "MÊS"
      Columns(1).DataField=   "orca_nr_Mes"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Revisão"
      Columns(2).DataField=   "orca_nr_Revisao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Cód. Estruturado"
      Columns(3).DataField=   "cere_cd_Estruturado"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Centro de Custo"
      Columns(4).DataField=   "cere_tx_Descricao"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Data da Revisão"
      Columns(5).DataField=   "orca_dt_Revisao"
      Columns(5).NumberFormat=   "dd/mm/yyyy"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "CCusto"
      Columns(6).DataField=   "cere_cd_PCR"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Gestor"
      Columns(7).DataField=   "func_tx_Nome"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1244"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1164"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=83100952"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=1244"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1164"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=513"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(1)._MinWidth=83100952"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1693"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1614"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=513"
      Splits(0)._ColumnProps(20)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(21)=   "Column(2)._MinWidth=296"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=516"
      Splits(0)._ColumnProps(27)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(28)=   "Column(4).Width=8070"
      Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=7990"
      Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=516"
      Splits(0)._ColumnProps(33)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(34)=   "Column(5).Width=2090"
      Splits(0)._ColumnProps(35)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._WidthInPix=2011"
      Splits(0)._ColumnProps(37)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._ColStyle=513"
      Splits(0)._ColumnProps(39)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(40)=   "Column(5)._MinWidth=84359632"
      Splits(0)._ColumnProps(41)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._ColStyle=516"
      Splits(0)._ColumnProps(46)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(47)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(48)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(49)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(51)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(7)._ColStyle=516"
      Splits(0)._ColumnProps(53)=   "Column(7).Order=8"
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=16,.parent=87,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=110,.parent=87,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=107,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=108,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=109,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=118,.parent=87,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=115,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=116,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=117,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=24,.parent=87"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=114,.parent=87"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=111,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=112,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=113,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=122,.parent=87,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=119,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=120,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=121,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=20,.parent=87"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=28,.parent=87"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=25,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=26,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=27,.parent=91"
      _StyleDefs(64)  =   "Named:id=33:Normal"
      _StyleDefs(65)  =   ":id=33,.parent=0"
      _StyleDefs(66)  =   "Named:id=34:Heading"
      _StyleDefs(67)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=34,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=35:Footing"
      _StyleDefs(70)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=36:Selected"
      _StyleDefs(72)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=37:Caption"
      _StyleDefs(74)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(75)  =   "Named:id=38:HighlightRow"
      _StyleDefs(76)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=39:EvenRow"
      _StyleDefs(78)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=40:OddRow"
      _StyleDefs(80)  =   ":id=40,.parent=33"
      _StyleDefs(81)  =   "Named:id=41:RecordSelector"
      _StyleDefs(82)  =   ":id=41,.parent=34"
      _StyleDefs(83)  =   "Named:id=42:FilterBar"
      _StyleDefs(84)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   495
      Left            =   0
      TabIndex        =   1
      Top             =   4050
      Width           =   9840
      _Version        =   65536
      _ExtentX        =   17357
      _ExtentY        =   873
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
      BevelOuter      =   0
      Begin VB.CommandButton CmdImportarOrcamento 
         Caption         =   "Im&portar"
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
         Left            =   4760
         TabIndex        =   11
         Top             =   90
         Width           =   900
      End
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
         Left            =   2800
         TabIndex        =   10
         Top             =   90
         Width           =   825
      End
      Begin VB.CommandButton CmdRevisao 
         Caption         =   "&Revisão"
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
         Left            =   3740
         TabIndex        =   9
         Top             =   90
         Width           =   900
      End
      Begin VB.CommandButton CmdInserir 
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
         Left            =   75
         TabIndex        =   8
         Top             =   90
         Width           =   825
      End
      Begin VB.CommandButton CmdAlterar 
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
         Left            =   960
         TabIndex        =   7
         Top             =   90
         Width           =   825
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
         Left            =   1880
         TabIndex        =   6
         Top             =   90
         Width           =   825
      End
      Begin VB.CommandButton cmdSelecao 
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
         Left            =   5760
         TabIndex        =   5
         Top             =   90
         Width           =   945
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
         Left            =   6840
         TabIndex        =   4
         Top             =   90
         Width           =   825
      End
      Begin VB.CommandButton Cmdimprimir 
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
         Left            =   7800
         TabIndex        =   3
         Top             =   90
         Width           =   930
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
         Left            =   8880
         TabIndex        =   2
         Top             =   90
         Width           =   825
      End
   End
End
Attribute VB_Name = "TelaOrcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim errLoop As ADODB.Error
Dim StrError As String
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer          ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String           ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String       ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long             ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String         ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

'Armazena valores globais do formulario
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

Private Sub CmdCopiar_Click()
  Dim XLV_BOOKMARK As Variant
  
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  'If Not FunVerifica_Permissao("FrmOrcamento", "4") Then Exit Sub
  
  XInserir = "C"
  'Define as variaveis necessárias no formulario de orçamento
  With XGO_ORCAMENTO
    .Ano = Adodc1.Recordset("orca_nr_Ano").Value
    .Mes = Adodc1.Recordset("orca_nr_Mes").Value
    .Revisao = Adodc1.Recordset("orca_nr_Revisao").Value
    .PCR = Adodc1.Recordset("cere_cd_PCR").Value
  End With
  Load FrmOrcamento
  FrmOrcamento.Show 1
  If XGB_RESPOSTA Then
    XLV_BOOKMARK = Adodc1.Recordset.bookmark
    FRM_Quantid = funOperacaoQuantid("+")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    Adodc1.Recordset.bookmark = XLV_BOOKMARK
  End If
End Sub

'Exclusão de regsitro
Private Sub CmdExcluir_Click()
  Dim XLI_OPCAO As Integer
  Dim XLI_Houve_Erro As Integer
  Dim XLT_SQL As String

  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  'If Not FunVerifica_Permissao("FrmOrcamento", "3") Then Exit Sub
  
  XLI_OPCAO = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
  If XLI_OPCAO = 1 Then  'Confirma exclusão
    On Error GoTo RotuloErro
    
    XLT_SQL = _
      "DELETE FROM FormaPagtoInvestimento " & _
      "WHERE orca_nr_ano =" & CStr(Adodc1.Recordset.Fields("orca_nr_ano")) & " AND " & _
      "orca_nr_mes =" & CStr(Adodc1.Recordset.Fields("orca_nr_mes")) & " AND " & _
      "orca_nr_revisao =" & CStr(Adodc1.Recordset.Fields("orca_nr_revisao")) & " AND " & _
      "cere_cd_PCR = '" & Adodc1.Recordset.Fields("cere_cd_PCR") & "'"
    Conexao.Execute XLT_SQL
    
    XLT_SQL = _
      "DELETE FROM Orcamento " & _
      "WHERE orca_nr_ano =" & CStr(Adodc1.Recordset.Fields("orca_nr_ano")) & " AND " & _
      "orca_nr_mes =" & CStr(Adodc1.Recordset.Fields("orca_nr_mes")) & " AND " & _
      "orca_nr_revisao =" & CStr(Adodc1.Recordset.Fields("orca_nr_revisao")) & " AND " & _
      "cere_cd_PCR = '" & Adodc1.Recordset.Fields("cere_cd_PCR") & "'"
    Conexao.Execute XLT_SQL
    
    FRM_Quantid = funOperacaoQuantid("-")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  End If
            
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
  TDBGrid1.Col = 0
  Exit Sub
  
RotuloErro:
  funTrataErros (ComMensagem)
End Sub



Private Sub CmdImportarOrcamento_Click()
    'Inclusão da rotina de segurança em 19/08/08 - Patrícia
    'If Not FunVerifica_Permissao("FrmOrcamento", "1") Then Exit Sub
    'Inserção de orçamento
    XInserir = "I"
    Load FrmImportaExcel
    FrmImportaExcel.Show 1
    
    FRM_Quantid = funOperacaoQuantid("+")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  
End Sub

'impressão da listagem
Private Sub CmdImprimir_Click()
    DesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Fabricantes")
    HabilitaBotoes
End Sub

Private Sub CmdRevisao_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  'If Not FunVerifica_Permissao("FrmOrcamento", "5") Then Exit Sub
  
  XInserir = "R"
  With XGO_ORCAMENTO
    .Ano = Adodc1.Recordset("orca_nr_Ano").Value
    .Mes = Adodc1.Recordset("orca_nr_Mes").Value
    .Revisao = Adodc1.Recordset("orca_nr_Revisao").Value + 1
    .PCR = Adodc1.Recordset("cere_cd_PCR").Value
  End With
  FrmOrcamento.Show 1
  If XGB_RESPOSTA Then
    FRM_Quantid = funOperacaoQuantid("+")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  End If
End Sub

'Fecha o formulario
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

'Seleção de filtro
Private Sub cmdSelecao_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    cmdSelecao.Enabled = False
    Set Formulario = TelaOrcamento
    TelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    MdiPrincipal.MousePointer = vbDefault
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        ContFil = Fil
    End If

    HabilitaBotoes
    
    TDBGrid1.SetFocus

End Sub

Private Sub Form_Activate()
  subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  Set Formulario = Me
  If Not PrimeiraVez Then TelaValoresGlobais "P"
  PrimeiraVez = False
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
  Set Formulario = TelaOrcamento
  Call SubAjustaTela
  subManutencaoJanelasAtivas "I", "TelaOrcamento"
  xLocalDescricao = "Fantasia"
  
  If Not FunVerifica_Permissao_SemMsg("TelaOrcamento", "1") Then
    subCarregaDadosNV Adodc1, "", "orca_nr_Ano DESC, orca_nr_revisao DESC, orca_nr_mes", "", "SELECT * FROM ConsORCTelaOrcamento WHERE func_cd_gestor = " & CStr(func_cd_operador)
   
  Else
    subCarregaDadosNV Adodc1, "", "orca_nr_Ano DESC, orca_nr_revisao DESC, orca_nr_mes", "", "SELECT * FROM ConsORCTelaOrcamento "
  End If
  
  
  
  HabilitaBotoes
  filtra_especial = False
  TelaValoresGlobais "G"
  PrimeiraVez = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  subManutencaoJanelasAtivas "R", "TelaOrcamento"
End Sub

Private Sub HabilitaBotoes()
  CmdInserir.Enabled = True
  If Not FunTabelaVazia(Adodc1) Then
     CmdAlterar.Enabled = True
     CmdExcluir.Enabled = True
     CmdImprimir.Enabled = True
     CmdOrdem.Enabled = True
     CmdRevisao.Enabled = True
  Else
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False
     CmdImprimir.Enabled = False
     CmdOrdem.Enabled = False
     CmdRevisao.Enabled = False
  End If
  
  CmdSair.Enabled = True
  'Verifica se tem Filtro Ativo
  If ContFil = 0 Then
    cmdSelecao.Enabled = False
  Else
    cmdSelecao.Enabled = True
  End If
End Sub

Private Sub CmdOrdem_Click()
  DesabilitaBotoes
  Set Formulario = TelaOrcamento
  TelaValoresGlobais "P"
  MdiPrincipal.MousePointer = vbHourglass
  TelaOrdem.Show 1
  MdiPrincipal.MousePointer = vbDefault
  TelaValoresGlobais "G"
  HabilitaBotoes
  TDBGrid1.SetFocus
End Sub


'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
  If Adodc1.Recordset.RecordCount <> 0 Then
    CmdAlterar_Click
  End If
End Sub

Private Sub CmdInserir_Click()
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  'If Not FunVerifica_Permissao("FrmOrcamento", "1") Then Exit Sub
  'Inserção de orçamento
  XInserir = "I"
  Load FrmOrcamento
  FrmOrcamento.Show 1
  If XGB_RESPOSTA Then
    FRM_Quantid = funOperacaoQuantid("+")
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  End If
End Sub

Private Sub CmdAlterar_Click()
  Dim XLV_BOOKMARK As Variant
  
  'Inclusão da rotina de segurança em 19/08/08 - Patrícia
  'If Not FunVerifica_Permissao("FrmOrcamento", "2") Then Exit Sub
  'ativa alteração de registro
  XInserir = "A"
  'Define as variaveis necessárias no formulario de orçamento
  With XGO_ORCAMENTO
    .Ano = Adodc1.Recordset("orca_nr_Ano").Value
    .Mes = Adodc1.Recordset("orca_nr_Mes").Value
    .Revisao = Adodc1.Recordset("orca_nr_Revisao").Value
    .PCR = Adodc1.Recordset("cere_cd_PCR").Value
  End With
  Load FrmOrcamento
  FrmOrcamento.Show 1
  If XGB_RESPOSTA Then
    XLV_BOOKMARK = Adodc1.Recordset.bookmark
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    Adodc1.Recordset.bookmark = XLV_BOOKMARK
  End If
End Sub

'desabilita botões
Private Sub DesabilitaBotoes()
  'Objetivo: Desabilita os Botões da Tela
  CmdInserir.Enabled = False
  CmdAlterar.Enabled = False
  CmdExcluir.Enabled = False
  CmdSair.Enabled = False
  CmdImprimir.Enabled = False
  CmdOrdem.Enabled = False
  CmdRevisao.Enabled = False
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaOrcamento
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
End Sub
