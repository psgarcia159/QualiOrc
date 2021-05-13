VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Begin VB.Form FrmOrcamento 
   Caption         =   "Manutenção de Orçamento"
   ClientHeight    =   10485
   ClientLeft      =   525
   ClientTop       =   1995
   ClientWidth     =   11100
   LinkTopic       =   "Form1"
   ScaleHeight     =   10485
   ScaleWidth      =   11100
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanMemoriaCalculo 
      Height          =   2055
      Left            =   2115
      TabIndex        =   62
      Top             =   2025
      Visible         =   0   'False
      Width           =   5010
      _Version        =   65536
      _ExtentX        =   8837
      _ExtentY        =   3625
      _StockProps     =   15
      Caption         =   " Memória de Cálculo"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.TextBox txtValorManual 
         Height          =   285
         Left            =   120
         TabIndex        =   78
         Top             =   1200
         Width           =   4695
      End
      Begin VB.CommandButton CmdRetMemoriaCalculo 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
         Height          =   285
         Left            =   4005
         TabIndex        =   65
         Top             =   1680
         Width           =   870
      End
      Begin VB.CommandButton CmdConfMemoriaCalculo 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
         Height          =   285
         Left            =   3045
         TabIndex        =   64
         Top             =   1680
         Width           =   870
      End
      Begin VB.TextBox TxtMemoriaCalculo 
         Height          =   450
         Left            =   120
         MaxLength       =   150
         MultiLine       =   -1  'True
         TabIndex        =   63
         Top             =   405
         Width           =   4695
      End
      Begin VB.Label lblValorManual 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Manual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   77
         Top             =   960
         Width           =   1335
      End
   End
   Begin Threed.SSPanel PanTipo 
      Height          =   4770
      Left            =   1320
      TabIndex        =   38
      Top             =   600
      Visible         =   0   'False
      Width           =   7815
      _Version        =   65536
      _ExtentX        =   13785
      _ExtentY        =   8414
      _StockProps     =   15
      Caption         =   "Forma de Pagamento do Investimento"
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
      Begin TabDlg.SSTab TabFormaPagto 
         Height          =   2805
         Left            =   180
         TabIndex        =   43
         Top             =   1485
         Width           =   7485
         _ExtentX        =   13203
         _ExtentY        =   4948
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Itens"
         TabPicture(0)   =   "FrmOrcamento.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraItens"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Forma de Pagamento"
         TabPicture(1)   =   "FrmOrcamento.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraFormaPagto"
         Tab(1).ControlCount=   1
         Begin VB.Frame FraItens 
            Height          =   2355
            Left            =   180
            TabIndex        =   49
            Top             =   360
            Width           =   7125
            Begin VB.CommandButton CmdFormaPagtoItem 
               Caption         =   "Forma Pagto"
               Height          =   285
               Left            =   5895
               TabIndex        =   61
               Top             =   1485
               Width           =   1125
            End
            Begin Threed.SSPanel PanFormaPagtoItem 
               Height          =   2190
               Left            =   540
               TabIndex        =   59
               Top             =   135
               Visible         =   0   'False
               Width           =   5010
               _Version        =   65536
               _ExtentX        =   8837
               _ExtentY        =   3863
               _StockProps     =   15
               Caption         =   "Forma Pagto do Item"
               ForeColor       =   16711680
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BorderWidth     =   1
               BevelInner      =   1
               Alignment       =   0
               Enabled         =   0   'False
               Begin VB.CommandButton CmdRetFormaPagto 
                  BackColor       =   &H00000000&
                  Caption         =   "&Retornar"
                  Height          =   285
                  Left            =   4005
                  TabIndex        =   76
                  Top             =   1845
                  Width           =   870
               End
               Begin VB.CommandButton CmdAlteraFPItem 
                  BackColor       =   &H00000000&
                  Caption         =   "&Alterar"
                  Height          =   285
                  Left            =   1035
                  TabIndex        =   75
                  Top             =   1845
                  Width           =   870
               End
               Begin Threed.SSPanel PanFormaPagtoItem2 
                  Height          =   1110
                  Left            =   225
                  TabIndex        =   68
                  Top             =   630
                  Visible         =   0   'False
                  Width           =   4560
                  _Version        =   65536
                  _ExtentX        =   8043
                  _ExtentY        =   1958
                  _StockProps     =   15
                  ForeColor       =   16711680
                  BackColor       =   12640511
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BorderWidth     =   1
                  BevelInner      =   1
                  Alignment       =   0
                  Enabled         =   0   'False
                  Begin VB.CommandButton CmdConfFormaPagtoItem 
                     BackColor       =   &H00000000&
                     Caption         =   "&Confirmar"
                     Height          =   285
                     Left            =   2610
                     TabIndex        =   74
                     Top             =   720
                     Width           =   870
                  End
                  Begin VB.CommandButton CmdRetFormaPagtoItem 
                     BackColor       =   &H00000000&
                     Caption         =   "&Retornar"
                     Height          =   285
                     Left            =   3555
                     TabIndex        =   73
                     Top             =   720
                     Width           =   870
                  End
                  Begin VB.TextBox TxtValorFPItem 
                     Height          =   315
                     Left            =   3000
                     TabIndex        =   69
                     Top             =   225
                     Width           =   1335
                  End
                  Begin MSComCtl2.DTPicker DtpVencimentoItem 
                     Height          =   315
                     Left            =   1290
                     TabIndex        =   70
                     Top             =   225
                     Width           =   1020
                     _ExtentX        =   1799
                     _ExtentY        =   556
                     _Version        =   393216
                     CustomFormat    =   "MM/yyyy"
                     Format          =   120324099
                     CurrentDate     =   37460
                  End
                  Begin VB.Label Label2 
                     Alignment       =   1  'Right Justify
                     BackStyle       =   0  'Transparent
                     Caption         =   "Valor:"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   255
                     Left            =   2430
                     TabIndex        =   72
                     Top             =   285
                     Width           =   540
                  End
                  Begin VB.Label Label1 
                     Alignment       =   1  'Right Justify
                     BackColor       =   &H00E0E0E0&
                     BackStyle       =   0  'Transparent
                     Caption         =   "Vencimento:"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   700
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     ForeColor       =   &H00000000&
                     Height          =   315
                     Left            =   135
                     TabIndex        =   71
                     Top             =   285
                     Width           =   1125
                  End
               End
               Begin VB.CommandButton CmdExcluiFPItem 
                  BackColor       =   &H00000000&
                  Caption         =   "&Excluir"
                  Height          =   285
                  Left            =   2040
                  TabIndex        =   67
                  Top             =   1830
                  Width           =   870
               End
               Begin VB.CommandButton CmdNovo 
                  BackColor       =   &H00000000&
                  Caption         =   "&Novo"
                  Height          =   285
                  Left            =   75
                  TabIndex        =   66
                  Top             =   1830
                  Width           =   870
               End
               Begin TrueDBGrid70.TDBGrid GridFormaPagtoItem 
                  Height          =   1380
                  Left            =   225
                  TabIndex        =   60
                  Top             =   360
                  Width           =   4590
                  _ExtentX        =   8096
                  _ExtentY        =   2434
                  _LayoutType     =   4
                  _RowHeight      =   12
                  _WasPersistedAsPixels=   0
                  Columns(0)._VlistStyle=   0
                  Columns(0)._MaxComboItems=   5
                  Columns(0).Caption=   "Codigo"
                  Columns(0).DataField=   ""
                  Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
                  Columns(1)._VlistStyle=   0
                  Columns(1)._MaxComboItems=   5
                  Columns(1).Caption=   "Vencimento"
                  Columns(1).DataField=   ""
                  Columns(1).NumberFormat=   "MM/yyyy"
                  Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
                  Columns(2)._VlistStyle=   0
                  Columns(2)._MaxComboItems=   5
                  Columns(2).Caption=   "Valor"
                  Columns(2).DataField=   ""
                  Columns(2).NumberFormat=   "Standard"
                  Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
                  Columns(3)._VlistStyle=   0
                  Columns(3)._MaxComboItems=   5
                  Columns(3).Caption=   "CodInterno"
                  Columns(3).DataField=   ""
                  Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
                  Columns(4)._VlistStyle=   0
                  Columns(4)._MaxComboItems=   5
                  Columns(4).Caption=   "CodItem"
                  Columns(4).DataField=   ""
                  Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
                  Columns.Count   =   5
                  Splits(0)._UserFlags=   0
                  Splits(0).ExtendRightColumn=   -1  'True
                  Splits(0).MarqueeStyle=   4
                  Splits(0).RecordSelectorWidth=   503
                  Splits(0).AllowColMove=   -1  'True
                  Splits(0).DividerColor=   12632256
                  Splits(0).SpringMode=   0   'False
                  Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
                  Splits(0)._ColumnProps(0)=   "Columns.Count=5"
                  Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
                  Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
                  Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
                  Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
                  Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=65808"
                  Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
                  Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
                  Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
                  Splits(0)._ColumnProps(9)=   "Column(1).Width=2619"
                  Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
                  Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2540"
                  Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
                  Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=66065"
                  Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
                  Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
                  Splits(0)._ColumnProps(16)=   "Column(2).Width=4763"
                  Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
                  Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=4683"
                  Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
                  Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=66066"
                  Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
                  Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
                  Splits(0)._ColumnProps(23)=   "Column(2)._MinWidth=33"
                  Splits(0)._ColumnProps(24)=   "Column(3).Width=2725"
                  Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
                  Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=2646"
                  Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
                  Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=65808"
                  Splits(0)._ColumnProps(29)=   "Column(3).Visible=0"
                  Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
                  Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
                  Splits(0)._ColumnProps(32)=   "Column(4).Width=2725"
                  Splits(0)._ColumnProps(33)=   "Column(4).DividerColor=0"
                  Splits(0)._ColumnProps(34)=   "Column(4)._WidthInPix=2646"
                  Splits(0)._ColumnProps(35)=   "Column(4)._EditAlways=0"
                  Splits(0)._ColumnProps(36)=   "Column(4)._ColStyle=65808"
                  Splits(0)._ColumnProps(37)=   "Column(4).Visible=0"
                  Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
                  Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
                  Splits.Count    =   1
                  PrintInfos(0)._StateFlags=   3
                  PrintInfos(0).Name=   "piInternal 0"
                  PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
                  PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
                  PrintInfos(0).PageHeaderHeight=   0
                  PrintInfos(0).PageFooterHeight=   0
                  PrintInfos.Count=   1
                  DataMode        =   4
                  DefColWidth     =   0
                  HeadLines       =   1
                  FootLines       =   1
                  MultipleLines   =   0
                  CellTipsWidth   =   0
                  DeadAreaBackColor=   12632256
                  RowDividerColor =   12632256
                  RowSubDividerColor=   12632256
                  DirectionAfterEnter=   1
                  MaxRows         =   250000
                  _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
                  _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
                  _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
                  _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
                  _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
                  _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
                  _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
                  _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
                  _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
                  _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
                  _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
                  _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
                  _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
                  _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
                  _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
                  _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
                  _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
                  _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=20,.parent=43"
                  _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
                  _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
                  _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
                  _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
                  _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44,.alignment=2"
                  _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
                  _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
                  _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=28,.parent=43,.alignment=1,.valignment=2"
                  _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=44,.alignment=2"
                  _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=45"
                  _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=47"
                  _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=24,.parent=43"
                  _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
                  _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
                  _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
                  _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=32,.parent=43"
                  _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=29,.parent=44"
                  _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=30,.parent=45"
                  _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=31,.parent=47"
                  _StyleDefs(56)  =   "Named:id=33:Normal"
                  _StyleDefs(57)  =   ":id=33,.parent=0"
                  _StyleDefs(58)  =   "Named:id=34:Heading"
                  _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
                  _StyleDefs(60)  =   ":id=34,.wraptext=-1"
                  _StyleDefs(61)  =   "Named:id=35:Footing"
                  _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
                  _StyleDefs(63)  =   "Named:id=36:Selected"
                  _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
                  _StyleDefs(65)  =   "Named:id=37:Caption"
                  _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
                  _StyleDefs(67)  =   "Named:id=38:HighlightRow"
                  _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
                  _StyleDefs(69)  =   "Named:id=39:EvenRow"
                  _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
                  _StyleDefs(71)  =   "Named:id=40:OddRow"
                  _StyleDefs(72)  =   ":id=40,.parent=33"
                  _StyleDefs(73)  =   "Named:id=41:RecordSelector"
                  _StyleDefs(74)  =   ":id=41,.parent=34"
                  _StyleDefs(75)  =   "Named:id=42:FilterBar"
                  _StyleDefs(76)  =   ":id=42,.parent=33"
               End
            End
            Begin Threed.SSPanel PanItens 
               Height          =   2190
               Left            =   540
               TabIndex        =   51
               Top             =   135
               Visible         =   0   'False
               Width           =   5010
               _Version        =   65536
               _ExtentX        =   8837
               _ExtentY        =   3863
               _StockProps     =   15
               Caption         =   " Cadastro de Itens"
               ForeColor       =   16711680
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BorderWidth     =   1
               BevelInner      =   1
               Alignment       =   0
               Enabled         =   0   'False
               Begin VB.TextBox TxtVlUnit 
                  Height          =   315
                  Left            =   2055
                  TabIndex        =   17
                  Top             =   1395
                  Width           =   885
               End
               Begin VB.TextBox TxtQtdItem 
                  Height          =   315
                  Left            =   570
                  TabIndex        =   16
                  Top             =   1395
                  Width           =   525
               End
               Begin VB.TextBox TxtDescricaoItem 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   15
                  Top             =   945
                  Width           =   3720
               End
               Begin VB.CommandButton CmdConfirmaItens 
                  BackColor       =   &H00000000&
                  Caption         =   "&Confirmar"
                  Height          =   285
                  Left            =   3045
                  TabIndex        =   19
                  Top             =   1830
                  Width           =   870
               End
               Begin VB.CommandButton CmdRetornaItens 
                  BackColor       =   &H00000000&
                  Caption         =   "&Retornar"
                  Height          =   285
                  Left            =   4005
                  TabIndex        =   20
                  Top             =   1830
                  Width           =   870
               End
               Begin VB.TextBox TxtValorItem 
                  Height          =   315
                  Left            =   3585
                  TabIndex        =   18
                  Top             =   1395
                  Width           =   1245
               End
               Begin MSComCtl2.DTPicker DtpAquisicao 
                  Height          =   315
                  Left            =   1125
                  TabIndex        =   14
                  Top             =   495
                  Width           =   1470
                  _ExtentX        =   2593
                  _ExtentY        =   556
                  _Version        =   393216
                  CheckBox        =   -1  'True
                  CustomFormat    =   "dd/MM/yyyy"
                  Format          =   120324099
                  CurrentDate     =   38625
               End
               Begin VB.Label LblVlUnit 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Vl. Unit.:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   1260
                  TabIndex        =   58
                  Top             =   1455
                  Width           =   765
               End
               Begin VB.Label LblAquisicao 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00E0E0E0&
                  BackStyle       =   0  'Transparent
                  Caption         =   "Aquisição:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   315
                  Left            =   135
                  TabIndex        =   57
                  Top             =   525
                  Width           =   945
               End
               Begin VB.Label LblQtdItem 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Qtd:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   -45
                  TabIndex        =   54
                  Top             =   1455
                  Width           =   585
               End
               Begin VB.Label LblDescricaoItem 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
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
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   -45
                  TabIndex        =   53
                  Top             =   1005
                  Width           =   1125
               End
               Begin VB.Label LblValorItem 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   2430
                  TabIndex        =   52
                  Top             =   1455
                  Width           =   1125
               End
            End
            Begin VB.CommandButton CmdAlteraItens 
               Caption         =   "A&lterar"
               Height          =   285
               Left            =   5895
               TabIndex        =   12
               Top             =   825
               Width           =   1125
            End
            Begin VB.CommandButton CmdExcluiItens 
               Caption         =   "E&xcluir"
               Height          =   285
               Left            =   5895
               TabIndex        =   13
               Top             =   1155
               Width           =   1125
            End
            Begin VB.CommandButton CmdInsereItens 
               Caption         =   "I&nserir"
               Height          =   285
               Left            =   5895
               TabIndex        =   11
               Top             =   495
               Width           =   1125
            End
            Begin TrueDBGrid70.TDBGrid GridItensInvestimento 
               Height          =   1920
               Left            =   225
               TabIndex        =   50
               Top             =   270
               Width           =   5625
               _ExtentX        =   9922
               _ExtentY        =   3387
               _LayoutType     =   4
               _RowHeight      =   12
               _WasPersistedAsPixels=   0
               Columns(0)._VlistStyle=   0
               Columns(0)._MaxComboItems=   5
               Columns(0).Caption=   "Codigo"
               Columns(0).DataField=   ""
               Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(1)._VlistStyle=   0
               Columns(1)._MaxComboItems=   5
               Columns(1).Caption=   "Aquisição"
               Columns(1).DataField=   ""
               Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(2)._VlistStyle=   0
               Columns(2)._MaxComboItems=   5
               Columns(2).Caption=   "Descrição"
               Columns(2).DataField=   ""
               Columns(2).NumberFormat=   "MM/yyyy"
               Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(3)._VlistStyle=   0
               Columns(3)._MaxComboItems=   5
               Columns(3).Caption=   "Qtd"
               Columns(3).DataField=   ""
               Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(4)._VlistStyle=   0
               Columns(4)._MaxComboItems=   5
               Columns(4).Caption=   "Vl. Unit."
               Columns(4).DataField=   ""
               Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(5)._VlistStyle=   0
               Columns(5)._MaxComboItems=   5
               Columns(5).Caption=   "Total"
               Columns(5).DataField=   ""
               Columns(5).NumberFormat=   "Standard"
               Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(6)._VlistStyle=   0
               Columns(6)._MaxComboItems=   5
               Columns(6).Caption=   "CodInternoItem"
               Columns(6).DataField=   ""
               Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns.Count   =   7
               Splits(0)._UserFlags=   0
               Splits(0).ExtendRightColumn=   -1  'True
               Splits(0).MarqueeStyle=   3
               Splits(0).RecordSelectorWidth=   503
               Splits(0).AllowColMove=   -1  'True
               Splits(0).DividerColor=   12632256
               Splits(0).SpringMode=   0   'False
               Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
               Splits(0)._ColumnProps(0)=   "Columns.Count=7"
               Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
               Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
               Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
               Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
               Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=65808"
               Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
               Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
               Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
               Splits(0)._ColumnProps(9)=   "Column(1).Width=1561"
               Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
               Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1482"
               Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
               Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=66065"
               Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
               Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
               Splits(0)._ColumnProps(16)=   "Column(2).Width=4022"
               Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
               Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=3942"
               Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
               Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=66065"
               Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
               Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
               Splits(0)._ColumnProps(23)=   "Column(3).Width=953"
               Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
               Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=873"
               Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
               Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=66066"
               Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
               Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
               Splits(0)._ColumnProps(30)=   "Column(3)._MinWidth=33"
               Splits(0)._ColumnProps(31)=   "Column(4).Width=1323"
               Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
               Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=1244"
               Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
               Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=66322"
               Splits(0)._ColumnProps(36)=   "Column(4).WrapText=1"
               Splits(0)._ColumnProps(37)=   "Column(4).Order=5"
               Splits(0)._ColumnProps(38)=   "Column(5).Width=1217"
               Splits(0)._ColumnProps(39)=   "Column(5).DividerColor=0"
               Splits(0)._ColumnProps(40)=   "Column(5)._WidthInPix=1138"
               Splits(0)._ColumnProps(41)=   "Column(5)._EditAlways=0"
               Splits(0)._ColumnProps(42)=   "Column(5)._ColStyle=66322"
               Splits(0)._ColumnProps(43)=   "Column(5).WrapText=1"
               Splits(0)._ColumnProps(44)=   "Column(5).Order=6"
               Splits(0)._ColumnProps(45)=   "Column(6).Width=2725"
               Splits(0)._ColumnProps(46)=   "Column(6).DividerColor=0"
               Splits(0)._ColumnProps(47)=   "Column(6)._WidthInPix=2646"
               Splits(0)._ColumnProps(48)=   "Column(6)._EditAlways=0"
               Splits(0)._ColumnProps(49)=   "Column(6)._ColStyle=65808"
               Splits(0)._ColumnProps(50)=   "Column(6).Visible=0"
               Splits(0)._ColumnProps(51)=   "Column(6).WrapText=1"
               Splits(0)._ColumnProps(52)=   "Column(6).Order=7"
               Splits.Count    =   1
               PrintInfos(0)._StateFlags=   3
               PrintInfos(0).Name=   "piInternal 0"
               PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
               PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
               PrintInfos(0).PageHeaderHeight=   0
               PrintInfos(0).PageFooterHeight=   0
               PrintInfos.Count=   1
               DataMode        =   4
               DefColWidth     =   0
               HeadLines       =   1
               FootLines       =   1
               MultipleLines   =   0
               CellTipsWidth   =   0
               DeadAreaBackColor=   12632256
               RowDividerColor =   12632256
               RowSubDividerColor=   12632256
               DirectionAfterEnter=   1
               MaxRows         =   250000
               _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
               _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
               _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
               _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
               _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
               _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
               _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
               _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
               _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
               _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
               _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
               _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
               _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
               _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
               _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
               _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
               _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
               _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=20,.parent=43"
               _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
               _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
               _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
               _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=58,.parent=43,.alignment=2"
               _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=55,.parent=44,.alignment=2"
               _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=56,.parent=45"
               _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=57,.parent=47"
               _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=16,.parent=43,.alignment=2"
               _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=44,.alignment=2"
               _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=45"
               _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=47"
               _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=28,.parent=43,.alignment=1,.valignment=2"
               _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=44,.alignment=2"
               _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=45"
               _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=47"
               _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=62,.parent=43,.alignment=1"
               _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=44,.alignment=1"
               _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=45"
               _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=47"
               _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=24,.parent=43,.alignment=1"
               _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=44,.alignment=1"
               _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=45"
               _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=47"
               _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=32,.parent=43"
               _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=44"
               _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=45"
               _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=47"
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
               _StyleDefs(76)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
               _StyleDefs(77)  =   "Named:id=39:EvenRow"
               _StyleDefs(78)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
               _StyleDefs(79)  =   "Named:id=40:OddRow"
               _StyleDefs(80)  =   ":id=40,.parent=33"
               _StyleDefs(81)  =   "Named:id=41:RecordSelector"
               _StyleDefs(82)  =   ":id=41,.parent=34"
               _StyleDefs(83)  =   "Named:id=42:FilterBar"
               _StyleDefs(84)  =   ":id=42,.parent=33"
            End
         End
         Begin VB.Frame FraFormaPagto 
            Height          =   2355
            Left            =   -74685
            TabIndex        =   44
            Top             =   360
            Width           =   6855
            Begin VB.CommandButton CmdInsereFPagto 
               Caption         =   "I&nserir"
               Height          =   285
               Left            =   5535
               TabIndex        =   21
               Top             =   495
               Width           =   1080
            End
            Begin VB.CommandButton CmdExcluiFPagto 
               Caption         =   "E&xcluir"
               Height          =   285
               Left            =   5535
               TabIndex        =   23
               Top             =   1155
               Width           =   1080
            End
            Begin VB.CommandButton CmdAlteraFPagto 
               Caption         =   "A&lterar"
               Height          =   285
               Left            =   5535
               TabIndex        =   22
               Top             =   825
               Width           =   1080
            End
            Begin Threed.SSPanel panFormaPagto 
               Height          =   1695
               Left            =   945
               TabIndex        =   45
               Top             =   540
               Visible         =   0   'False
               Width           =   3525
               _Version        =   65536
               _ExtentX        =   6218
               _ExtentY        =   2990
               _StockProps     =   15
               Caption         =   "Cadastro de Forma de Pagamento"
               ForeColor       =   16711680
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BorderWidth     =   1
               BevelInner      =   1
               Alignment       =   0
               Enabled         =   0   'False
               Begin VB.TextBox TxtValorPagto 
                  Height          =   315
                  Left            =   1515
                  TabIndex        =   25
                  Top             =   855
                  Width           =   1380
               End
               Begin VB.CommandButton CmdSairFPagto 
                  BackColor       =   &H00000000&
                  Caption         =   "&Retornar"
                  Height          =   240
                  Left            =   2520
                  TabIndex        =   27
                  Top             =   1335
                  Width           =   870
               End
               Begin VB.CommandButton CmdConfirmaFPagto 
                  BackColor       =   &H00000000&
                  Caption         =   "&Confirmar"
                  Height          =   240
                  Left            =   1605
                  TabIndex        =   26
                  Top             =   1335
                  Width           =   870
               End
               Begin MSComCtl2.DTPicker DtpVencimento 
                  Height          =   315
                  Left            =   1515
                  TabIndex        =   24
                  Top             =   405
                  Width           =   1380
                  _ExtentX        =   2434
                  _ExtentY        =   556
                  _Version        =   393216
                  CustomFormat    =   "MM/yyyy"
                  Format          =   120324099
                  CurrentDate     =   37460
               End
               Begin VB.Label LblVencimento 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00E0E0E0&
                  BackStyle       =   0  'Transparent
                  Caption         =   "Vencimento:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   315
                  Left            =   360
                  TabIndex        =   47
                  Top             =   465
                  Width           =   1125
               End
               Begin VB.Label LblValorPagto 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor:"
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   360
                  TabIndex        =   46
                  Top             =   870
                  Width           =   1125
               End
            End
            Begin TrueDBGrid70.TDBGrid GridFormaPagto 
               Height          =   1920
               Left            =   225
               TabIndex        =   48
               Top             =   270
               Width           =   5175
               _ExtentX        =   9128
               _ExtentY        =   3387
               _LayoutType     =   4
               _RowHeight      =   12
               _WasPersistedAsPixels=   0
               Columns(0)._VlistStyle=   0
               Columns(0)._MaxComboItems=   5
               Columns(0).Caption=   "Codigo"
               Columns(0).DataField=   ""
               Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(1)._VlistStyle=   0
               Columns(1)._MaxComboItems=   5
               Columns(1).Caption=   "Vencimento"
               Columns(1).DataField=   ""
               Columns(1).NumberFormat=   "MM/yyyy"
               Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(2)._VlistStyle=   0
               Columns(2)._MaxComboItems=   5
               Columns(2).Caption=   "Valor"
               Columns(2).DataField=   ""
               Columns(2).NumberFormat=   "Standard"
               Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns(3)._VlistStyle=   0
               Columns(3)._MaxComboItems=   5
               Columns(3).Caption=   "CodInterno"
               Columns(3).DataField=   ""
               Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
               Columns.Count   =   4
               Splits(0)._UserFlags=   0
               Splits(0).ExtendRightColumn=   -1  'True
               Splits(0).MarqueeStyle=   3
               Splits(0).RecordSelectorWidth=   503
               Splits(0).AllowColMove=   -1  'True
               Splits(0).DividerColor=   12632256
               Splits(0).SpringMode=   0   'False
               Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
               Splits(0)._ColumnProps(0)=   "Columns.Count=4"
               Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
               Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
               Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
               Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
               Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=65808"
               Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
               Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
               Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
               Splits(0)._ColumnProps(9)=   "Column(1).Width=3572"
               Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
               Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=3493"
               Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
               Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=66065"
               Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
               Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
               Splits(0)._ColumnProps(16)=   "Column(2).Width=4763"
               Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
               Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=4683"
               Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
               Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=66066"
               Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
               Splits(0)._ColumnProps(22)=   "Column(2).AllowFocus=0"
               Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
               Splits(0)._ColumnProps(24)=   "Column(2)._MinWidth=33"
               Splits(0)._ColumnProps(25)=   "Column(3).Width=2725"
               Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
               Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=2646"
               Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
               Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=65808"
               Splits(0)._ColumnProps(30)=   "Column(3).Visible=0"
               Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
               Splits(0)._ColumnProps(32)=   "Column(3).Order=4"
               Splits.Count    =   1
               PrintInfos(0)._StateFlags=   3
               PrintInfos(0).Name=   "piInternal 0"
               PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
               PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
               PrintInfos(0).PageHeaderHeight=   0
               PrintInfos(0).PageFooterHeight=   0
               PrintInfos.Count=   1
               DataMode        =   4
               DefColWidth     =   0
               HeadLines       =   1
               FootLines       =   1
               MultipleLines   =   0
               CellTipsWidth   =   0
               DeadAreaBackColor=   12632256
               RowDividerColor =   12632256
               RowSubDividerColor=   12632256
               DirectionAfterEnter=   1
               MaxRows         =   250000
               _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
               _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
               _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
               _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
               _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
               _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
               _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
               _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
               _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
               _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
               _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
               _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
               _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
               _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
               _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
               _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
               _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
               _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=20,.parent=43"
               _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
               _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
               _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
               _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
               _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44,.alignment=2"
               _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
               _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
               _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=28,.parent=43,.alignment=1,.valignment=2"
               _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=25,.parent=44,.alignment=2"
               _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=26,.parent=45"
               _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=27,.parent=47"
               _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=24,.parent=43"
               _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
               _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
               _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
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
               _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
               _StyleDefs(65)  =   "Named:id=39:EvenRow"
               _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
               _StyleDefs(67)  =   "Named:id=40:OddRow"
               _StyleDefs(68)  =   ":id=40,.parent=33"
               _StyleDefs(69)  =   "Named:id=41:RecordSelector"
               _StyleDefs(70)  =   ":id=41,.parent=34"
               _StyleDefs(71)  =   "Named:id=42:FilterBar"
               _StyleDefs(72)  =   ":id=42,.parent=33"
            End
         End
      End
      Begin VB.Frame FraDepreciacao 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Depreciação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1050
         Left            =   180
         TabIndex        =   40
         Top             =   360
         Width           =   7485
         Begin VB.TextBox TxtVlDepreciacao 
            Height          =   315
            Left            =   3375
            TabIndex        =   8
            Top             =   240
            Width           =   1050
         End
         Begin VB.TextBox TxtDepreciacao 
            Height          =   315
            Left            =   1260
            MaxLength       =   6
            TabIndex        =   7
            Top             =   240
            Width           =   600
         End
         Begin MSAdodcLib.Adodc DatContaDepreciacao 
            Height          =   330
            Left            =   3780
            Top             =   585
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
         Begin Threed.SSCommand CmdLimpar 
            Height          =   330
            Left            =   7005
            TabIndex        =   55
            Top             =   630
            Width           =   345
            _Version        =   65536
            _ExtentX        =   609
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmOrcamento.frx":0038
            Picture         =   "FrmOrcamento.frx":048A
         End
         Begin MSMask.MaskEdBox Mskconta 
            Height          =   330
            Left            =   1260
            TabIndex        =   9
            Top             =   630
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboPlanoContas 
            Bindings        =   "FrmOrcamento.frx":059C
            Height          =   330
            Left            =   2010
            TabIndex        =   10
            Top             =   630
            Width           =   4965
            _ExtentX        =   8758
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
         Begin VB.Label LblConta 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Left            =   90
            TabIndex        =   56
            Top             =   675
            Width           =   1125
         End
         Begin VB.Label LblVlDepreciacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Valor Depreciado:"
            Height          =   255
            Left            =   2070
            TabIndex        =   42
            Top             =   270
            Width           =   1275
         End
         Begin VB.Label LblTxDepreciacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Tx Depreciação:"
            Height          =   255
            Left            =   45
            TabIndex        =   41
            Top             =   270
            Width           =   1185
         End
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
         Height          =   330
         Left            =   6690
         TabIndex        =   29
         Top             =   4350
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
         Height          =   330
         Left            =   5655
         TabIndex        =   28
         Top             =   4350
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin MSAdodcLib.Adodc datContas 
      Height          =   330
      Left            =   540
      Top             =   1740
      Visible         =   0   'False
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
      Caption         =   "datContas"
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
   Begin MSAdodcLib.Adodc DatCrDestino 
      Height          =   330
      Left            =   3960
      Top             =   540
      Visible         =   0   'False
      Width           =   2895
      _ExtentX        =   5106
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
      Caption         =   "DatCrDestino"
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
   Begin Threed.SSPanel panBotoes 
      Align           =   2  'Align Bottom
      Height          =   990
      Left            =   0
      TabIndex        =   35
      Top             =   9495
      Width           =   11100
      _Version        =   65536
      _ExtentX        =   19579
      _ExtentY        =   1746
      _StockProps     =   15
      BackColor       =   13160660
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
      Begin VB.TextBox txtAdministracao 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7800
         TabIndex        =   80
         Top             =   240
         Width           =   1410
      End
      Begin VB.CommandButton CmdInvestimento 
         Caption         =   "&Base Caixa"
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
         Height          =   360
         Left            =   4455
         TabIndex        =   6
         Top             =   540
         Width           =   1470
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
         Height          =   360
         Left            =   3000
         TabIndex        =   5
         Top             =   540
         Width           =   1335
      End
      Begin VB.CommandButton CmdGravar 
         Caption         =   "&Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   60
         TabIndex        =   3
         Top             =   540
         Width           =   1380
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1530
         TabIndex        =   4
         Top             =   540
         Width           =   1380
      End
      Begin VB.Label lblAdministracao 
         Alignment       =   1  'Right Justify
         Caption         =   "Administração (-):"
         Height          =   375
         Left            =   6120
         TabIndex        =   79
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "0,00"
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
         Height          =   195
         Left            =   7500
         TabIndex        =   37
         Top             =   660
         Width           =   1605
      End
      Begin VB.Label LblTot 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Orçado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6120
         TabIndex        =   36
         Top             =   615
         Width           =   1305
      End
   End
   Begin Threed.SSPanel PanPedido 
      Align           =   1  'Align Top
      Height          =   990
      Left            =   0
      TabIndex        =   30
      Top             =   0
      Width           =   11100
      _Version        =   65536
      _ExtentX        =   19579
      _ExtentY        =   1746
      _StockProps     =   15
      ForeColor       =   4210688
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Begin VB.CommandButton CmdItens 
         Caption         =   "&Preencher Planilha"
         Height          =   660
         Left            =   7680
         TabIndex        =   2
         Top             =   165
         Width           =   1350
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   2280
         TabIndex        =   0
         Top             =   150
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CalendarTitleBackColor=   -2147483637
         CalendarTrailingForeColor=   0
         CustomFormat    =   "MM/yyyy"
         Format          =   120324099
         CurrentDate     =   37624
      End
      Begin MSDataListLib.DataCombo CboCrDestino 
         Bindings        =   "FrmOrcamento.frx":05BE
         Height          =   315
         Left            =   1740
         TabIndex        =   1
         Top             =   540
         Width           =   5760
         _ExtentX        =   10160
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "Descricao"
         BoundColumn     =   "cere_cd_PCR"
         Text            =   "CboCrDestino"
      End
      Begin VB.Label LblRevisao 
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   4890
         TabIndex        =   34
         Top             =   210
         Width           =   555
      End
      Begin VB.Label LblRev 
         Caption         =   "Revisão:"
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
         TabIndex        =   33
         Top             =   210
         Width           =   825
      End
      Begin VB.Label LblCrDestino 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   150
         TabIndex        =   32
         Top             =   585
         Width           =   1440
      End
      Begin VB.Label LblMesAno 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Mês/Ano do Orçamento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   150
         TabIndex        =   31
         Top             =   210
         Width           =   2085
      End
   End
   Begin TrueOleDBGrid70.TDBGrid GrdItens 
      Align           =   1  'Align Top
      Bindings        =   "FrmOrcamento.frx":05D9
      Height          =   7965
      Left            =   0
      TabIndex        =   39
      Top             =   990
      Width           =   11100
      _ExtentX        =   19579
      _ExtentY        =   14049
      _LayoutType     =   4
      _RowHeight      =   19
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Estruturado"
      Columns(0).DataField=   "CodEstruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição da Conta Contábil"
      Columns(1).DataField=   "Descricao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Valor Orçado"
      Columns(2).DataField=   "VlOrcado"
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   64
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Valor Manual"
      Columns(3).DataField=   "ValorManual"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Tipo"
      Columns(4).DataField=   "tipo"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "BaseCaixa"
      Columns(5).DataField=   "BaseCaixa"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Classificacao"
      Columns(6).DataField=   "Classificacao"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "TxDepreciacao"
      Columns(7).DataField=   "TxDepreciacao"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "VlDepreciacao"
      Columns(8).DataField=   "VlDepreciacao"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   4
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "MemoriaCalculo"
      Columns(9).DataField=   "MemoriaCalculo"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   10
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=10"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2302"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2223"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1057296"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=11959"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=11880"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1057296"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1879"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1799"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049106"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(26)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=1049105"
      Splits(0)._ColumnProps(31)=   "Column(3).Visible=0"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(34)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(35)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(37)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=1049104"
      Splits(0)._ColumnProps(39)=   "Column(4).Visible=0"
      Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(41)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(42)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=1049104"
      Splits(0)._ColumnProps(47)=   "Column(5).Visible=0"
      Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(50)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=1049104"
      Splits(0)._ColumnProps(55)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(6)._MinWidth=1952672080"
      Splits(0)._ColumnProps(59)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=1049104"
      Splits(0)._ColumnProps(64)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(67)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(68)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(70)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=1049104"
      Splits(0)._ColumnProps(72)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(73)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(75)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(76)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(77)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(78)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(79)=   "Column(9)._ColStyle=1049104"
      Splits(0)._ColumnProps(80)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(81)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(83)=   "Column(9)._MinWidth=830358848"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2,5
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
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.bold=0,.fontsize=825"
      _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.alignment=2"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=0,.fontsize=825"
      _StyleDefs(11)  =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(27)  =   ":id=44,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(28)  =   ":id=44,.fontname=MS Sans Serif"
      _StyleDefs(29)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(31)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(32)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(33)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(34)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(35)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(36)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(37)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(38)  =   "Splits(0).Columns(0).Style:id=70,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(39)  =   ":id=70,.wraptext=-1,.locked=-1"
      _StyleDefs(40)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=45"
      _StyleDefs(42)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=47"
      _StyleDefs(43)  =   "Splits(0).Columns(1).Style:id=66,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(44)  =   ":id=66,.wraptext=-1,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=44,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=45"
      _StyleDefs(47)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=47"
      _StyleDefs(48)  =   "Splits(0).Columns(2).Style:id=78,.parent=43,.alignment=1,.locked=0"
      _StyleDefs(49)  =   "Splits(0).Columns(2).HeadingStyle:id=75,.parent=44"
      _StyleDefs(50)  =   "Splits(0).Columns(2).FooterStyle:id=76,.parent=45"
      _StyleDefs(51)  =   "Splits(0).Columns(2).EditorStyle:id=77,.parent=47"
      _StyleDefs(52)  =   "Splits(0).Columns(3).Style:id=74,.parent=43,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(3).HeadingStyle:id=71,.parent=44"
      _StyleDefs(54)  =   "Splits(0).Columns(3).FooterStyle:id=72,.parent=45"
      _StyleDefs(55)  =   "Splits(0).Columns(3).EditorStyle:id=73,.parent=47"
      _StyleDefs(56)  =   "Splits(0).Columns(4).Style:id=62,.parent=43"
      _StyleDefs(57)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=44"
      _StyleDefs(58)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=45"
      _StyleDefs(59)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=47"
      _StyleDefs(60)  =   "Splits(0).Columns(5).Style:id=16,.parent=43"
      _StyleDefs(61)  =   "Splits(0).Columns(5).HeadingStyle:id=13,.parent=44"
      _StyleDefs(62)  =   "Splits(0).Columns(5).FooterStyle:id=14,.parent=45"
      _StyleDefs(63)  =   "Splits(0).Columns(5).EditorStyle:id=15,.parent=47"
      _StyleDefs(64)  =   "Splits(0).Columns(6).Style:id=20,.parent=43"
      _StyleDefs(65)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
      _StyleDefs(66)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
      _StyleDefs(67)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
      _StyleDefs(68)  =   "Splits(0).Columns(7).Style:id=24,.parent=43"
      _StyleDefs(69)  =   "Splits(0).Columns(7).HeadingStyle:id=21,.parent=44"
      _StyleDefs(70)  =   "Splits(0).Columns(7).FooterStyle:id=22,.parent=45"
      _StyleDefs(71)  =   "Splits(0).Columns(7).EditorStyle:id=23,.parent=47"
      _StyleDefs(72)  =   "Splits(0).Columns(8).Style:id=28,.parent=43"
      _StyleDefs(73)  =   "Splits(0).Columns(8).HeadingStyle:id=25,.parent=44"
      _StyleDefs(74)  =   "Splits(0).Columns(8).FooterStyle:id=26,.parent=45"
      _StyleDefs(75)  =   "Splits(0).Columns(8).EditorStyle:id=27,.parent=47"
      _StyleDefs(76)  =   "Splits(0).Columns(9).Style:id=32,.parent=43"
      _StyleDefs(77)  =   "Splits(0).Columns(9).HeadingStyle:id=29,.parent=44"
      _StyleDefs(78)  =   "Splits(0).Columns(9).FooterStyle:id=30,.parent=45"
      _StyleDefs(79)  =   "Splits(0).Columns(9).EditorStyle:id=31,.parent=47"
      _StyleDefs(80)  =   "Named:id=33:Normal"
      _StyleDefs(81)  =   ":id=33,.parent=0"
      _StyleDefs(82)  =   "Named:id=34:Heading"
      _StyleDefs(83)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(84)  =   ":id=34,.wraptext=-1"
      _StyleDefs(85)  =   "Named:id=35:Footing"
      _StyleDefs(86)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(87)  =   "Named:id=36:Selected"
      _StyleDefs(88)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(89)  =   "Named:id=37:Caption"
      _StyleDefs(90)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(91)  =   "Named:id=38:HighlightRow"
      _StyleDefs(92)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(93)  =   "Named:id=39:EvenRow"
      _StyleDefs(94)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(95)  =   "Named:id=40:OddRow"
      _StyleDefs(96)  =   ":id=40,.parent=33"
      _StyleDefs(97)  =   "Named:id=41:RecordSelector"
      _StyleDefs(98)  =   ":id=41,.parent=34"
      _StyleDefs(99)  =   "Named:id=42:FilterBar"
      _StyleDefs(100) =   ":id=42,.parent=33"
   End
End
Attribute VB_Name = "FrmOrcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XFT_ULTREVISAO As String    'Definir se a revisão que se esta alterando/incluindo é a ultima
Dim XFormaPagto As String
Dim XItens As String
Dim XFPItens As String

Dim Vetor As New XArray         'Vetor geral de Forma de Pagto
Dim VetorAux As New XArray      'Vetor de Forma de Pagto da conta selecionada

Dim VetorItem As New XArray     'Vetor geral de Itens
Dim VetorItemAux As New XArray  'Vetor de Itens da conta selecionada

Dim VetorFPItem As New XArray     'Vetor geral de Forma de Pagtos dos Itens
Dim VetorFPItemAux As New XArray  'Vetor de Forma de Pagtos de Itens da conta selecionada

Dim XLL_CODINTERNO As Long       'Código sequencial do vetor de forma de pagamento (garante a unicidade do registro)
Dim XLL_CODINTERNOITEM As Long   'Código sequencial do vetor de Itens (garante a unicidade do registro)
Dim XLL_CODINTERNOFPITEM As Long 'Código sequencial do vetor de Forma de Pagto de Itens (garante a unicidade do registro)

Dim DescCol As TrueOleDBGrid70.Column

Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatContaDepreciacao.Recordset.bookmark = CboPlanoContas.SelectedItem
    If DatContaDepreciacao.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPlanoContas.BoundText = Mskconta.Text
      CboPlanoContas.SetFocus
      Exit Sub
    End If
    Mskconta.Text = CboPlanoContas.BoundText
  End If
End Sub

Private Sub CmdAlteraFPItem_Click()
    XFPItens = "A"
    
    DtpVencimentoItem.Value = GridFormaPagtoItem.Columns("Vencimento").Text
    TxtValorFPItem.Text = Format(GridFormaPagtoItem.Columns("Valor").Text, "Standard")
    
    PanFormaPagtoItem2.Visible = True
    PanFormaPagtoItem2.Enabled = True
    
    CmdNovo.Enabled = False
    CmdAlteraFPItem.Enabled = False
    CmdExcluiFPItem.Enabled = False
    
End Sub

Private Sub CmdAlteraItens_Click()
    XItens = "A"
    
    TxtDescricaoItem.Text = GridItensInvestimento.Columns("Descrição").Text
    TxtQtdItem.Text = GridItensInvestimento.Columns("Qtd").Text
    TxtVlUnit.Text = Format(GridItensInvestimento.Columns("Vl. Unit.").Text, "Standard")
    TxtValorItem.Text = Format(GridItensInvestimento.Columns("Total").Text, "Standard")
    
    PanItens.Visible = True
    PanItens.Enabled = True
    
    TxtDescricaoItem.SetFocus
    
    CmdInsereItens.Enabled = False
    CmdAlteraItens.Enabled = False
    CmdExcluiItens.Enabled = False
    
End Sub

Private Sub CmdCancelar_Click()
    Dim XLV_BOOKMARK As Variant
    Dim XLF_TOTAL As Currency
  
    'As linhas abaixo foram comentadas para que o valor da planilha orçamentária não seja calculado com base
    'na soma da forma de pagto, pois haverão casos onde a forma de pagto será > que o valor do orçamento no mês.
    'If Trim(GrdItens.Columns("Classificacao")) = "I" Then
    '    XLF_TOTAL = funSomaColuna(VetorItemAux, 5)
    'ElseIf GrdItens.Columns("BaseCaixa") = "S" Then
    '    XLF_TOTAL = funSomaColuna(VetorAux, 2)
    'End If
  
    'Conexao.Execute _
        "UPDATE #Orcamento SET" & _
        "  VlOrcado = " & FunTrataFloat(Format(XLF_TOTAL, "standard")) & "," & _
        "  TxDepreciacao = " & FunNuloBanco(TxtDepreciacao.Text) & "," & _
        "  VlDepreciacao = " & FunNuloBanco(TxtVlDepreciacao.Text) & "" & _
        " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"

    Conexao.Execute _
        "UPDATE #Orcamento SET" & _
        "  TxDepreciacao = " & FunNuloBanco(TxtDepreciacao.Text) & "," & _
        "  VlDepreciacao = " & FunNuloBanco(TxtVlDepreciacao.Text) & "" & _
        " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
        
    Conexao.Execute _
        "UPDATE #Orcamento SET" & _
        " VlOrcado = #Orcamento.VlOrcado + " & FunTrataFloat(Format(TxtVlDepreciacao, "standard")) & "" & _
        " WHERE #Orcamento.CodEstruturado = '" & DatContaDepreciacao.Recordset.Fields("plco_cd_Estruturado") & "'"

    GridItensInvestimento.MoveFirst
    PanTipo.Visible = False
    PanFormaPagtoItem.Visible = False
    
    XLV_BOOKMARK = datContas.Recordset.bookmark
    datContas.Recordset.Update
    subCarregarGrid
    datContas.Recordset.bookmark = XLV_BOOKMARK
    GrdItens.Refresh
    
End Sub

Private Sub CmdConfFormaPagtoItem_Click()
    Dim Cont As Integer
    Dim ContAux As Integer
    Dim x As Integer
    Dim VetorCampos As Variant

    If TxtValorFPItem.Text = "" Then
        MsgBox "Todos os Campos são obrigatórios", vbCritical, "ATENÇÃO"
        TxtValorFPItem.SetFocus
        Exit Sub
    End If
    
    If XFPItens = "I" Then
        'subInsereRegistroVetor Array(Format(DtpVencimento.Value, "dd/mm/yyyy"), TxtValorPagto.Text), Vetor, GridFormaPagto

        'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do GridFormaPagto
        'Vetor - vetor que será preenchido
        'GridFormaPagto - GridFormaPagto que será preenchido
        XLL_CODINTERNOFPITEM = XLL_CODINTERNOFPITEM + 1
        VetorCampos = Array(datContas.Recordset.Fields("conta"), DtpVencimentoItem.Value, TxtValorFPItem.Text, XLL_CODINTERNOFPITEM, GridItensInvestimento.Columns("CodInternoItem"))

        If VetorFPItem.UpperBound(1) <> 0 Or VetorFPItem(VetorFPItem.UpperBound(1), 0) <> Empty Then
        'If VetorFPItem.UpperBound(1) <> 0 Or VetorFPItem(0, 0) <> Empty Then
            VetorFPItem.Insert 1, VetorFPItem.UpperBound(1) + 1
            If VetorFPItemAux.UpperBound(1) <> 0 Or VetorFPItemAux(0, 0) <> Empty Then
                VetorFPItemAux.Insert 1, VetorFPItemAux.UpperBound(1) + 1
            End If
            GridFormaPagtoItem.MoveNext
        End If
        Cont = VetorFPItem.UpperBound(1)
        ContAux = VetorFPItemAux.UpperBound(1)
        For x = 0 To GridFormaPagtoItem.Columns.Count - 1
            subSetaVal VetorFPItem, Cont, x, FunNulo(VetorCampos(x))
            subSetaVal VetorFPItemAux, ContAux, x, FunNulo(VetorCampos(x))
            GridFormaPagtoItem.Columns(x).Text = VetorCampos(x)
            'GridFormaPagtoItem.Update
        Next
        With GridFormaPagtoItem
            .ReBind
        End With
    ElseIf XFPItens = "A" Then
        Dim y As Integer

        For y = 0 To VetorFPItem.UpperBound(1)
            If VetorFPItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) And VetorFPItem(y, 3) = VetorFPItemAux(GridFormaPagtoItem.bookmark, 3) And VetorFPItem(y, 4) = GridItensInvestimento.Columns("CodInternoItem") Then
                VetorFPItem(y, 1) = DtpVencimentoItem.Value
                VetorFPItem(y, 2) = TxtValorFPItem.Text
            End If
        Next

        GridFormaPagtoItem.Columns("Vencimento").Text = Format(DtpVencimentoItem.Value, "MM,yyyy")
        VetorFPItemAux(GridFormaPagtoItem.bookmark, 1) = DtpVencimentoItem.Value
        GridFormaPagtoItem.Columns("Valor").Text = TxtValorFPItem.Text
        VetorFPItemAux(GridFormaPagtoItem.bookmark, 2) = TxtValorFPItem.Text
        GridFormaPagtoItem.Update
    End If
    
    PanFormaPagtoItem2.Visible = False
    PanFormaPagtoItem2.Enabled = False
    
    If VetorFPItem(0, 0) <> Empty Then
        CmdAlteraFPItem.Enabled = True
        CmdExcluiFPItem.Enabled = True
        CmdNovo.Enabled = True
    Else
        CmdNovo.Enabled = True
    End If
    
    GridFormaPagtoItem.Enabled = True
    
    'CmdNovo.Enabled = True
    'CmdConfFormaPagtoItem.Enabled = False
End Sub

Private Sub CmdConfirmaItens_Click()
    Dim Cont As Integer
    Dim ContAux As Integer
    Dim x As Integer
    Dim VetorCampos As Variant

    If TxtValorItem.Text = "" Or TxtDescricaoItem.Text = "" Or TxtQtdItem.Text = "" Or TxtVlUnit.Text = "" Then
        MsgBox "Todos os campos são obrigatórios", vbCritical, "ATENÇÃO"
        TxtDescricaoItem.SetFocus
        Exit Sub
    End If
    
    If XItens = "I" Then
        'subInsereRegistroVetor Array(Format(DtpVencimento.Value, "dd/mm/yyyy"), TxtValorPagto.Text), Vetor, GridFormaPagto
                
        'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do Grid
        'Vetor - vetor que será preenchido
        'Grid - Grid que será preenchido
        XLL_CODINTERNOITEM = XLL_CODINTERNOITEM + 1
        VetorCampos = Array(datContas.Recordset.Fields("conta"), DtpAquisicao.Value, TxtDescricaoItem.Text, TxtQtdItem.Text, TxtVlUnit.Text, TxtValorItem.Text, XLL_CODINTERNOITEM)
    
        If VetorItem.UpperBound(1) <> 0 Or VetorItem(0, 0) <> Empty Then
            VetorItem.Insert 1, VetorItem.UpperBound(1) + 1
            If VetorItemAux.UpperBound(1) <> 0 Or VetorItemAux(0, 0) <> Empty Then
                VetorItemAux.Insert 1, VetorItemAux.UpperBound(1) + 1
            End If
            GridItensInvestimento.MoveNext
        End If
        Cont = VetorItem.UpperBound(1)
        ContAux = VetorItemAux.UpperBound(1)
        For x = 0 To GridItensInvestimento.Columns.Count - 1
            subSetaVal VetorItem, Cont, x, FunNulo(VetorCampos(x))
            subSetaVal VetorItemAux, ContAux, x, FunNulo(VetorCampos(x))
            GridItensInvestimento.Columns(x).Text = VetorCampos(x)
            'GridItensInvestimento.Update
        Next
        With GridItensInvestimento
            .ReBind
        End With
    ElseIf XItens = "A" Then
        Dim y As Integer
            
        For y = 0 To VetorItem.UpperBound(1)
            'If Vetor(Y, 0) = CStr(datContas.Recordset.Fields("conta")) And Month(Vetor(Y, 1)) = Month(DtpVencimento.Value) And Year(Vetor(Y, 1)) = Year(DtpVencimento.Value) Then
            If VetorItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) And VetorItem(y, 6) = VetorItemAux(GridItensInvestimento.bookmark, 6) Then
                VetorItem(y, 1) = DtpAquisicao.Value
                VetorItem(y, 2) = TxtDescricaoItem.Text
                VetorItem(y, 3) = TxtQtdItem.Text
                VetorItem(y, 4) = TxtVlUnit.Text
                VetorItem(y, 5) = TxtValorItem.Text
            End If
        Next
            
        GridItensInvestimento.Columns("Aquisição").Text = DtpAquisicao.Value
        VetorItemAux(GridItensInvestimento.bookmark, 1) = DtpAquisicao.Value
        GridItensInvestimento.Columns("Descrição").Text = TxtDescricaoItem
        VetorItemAux(GridItensInvestimento.bookmark, 2) = TxtDescricaoItem
        GridItensInvestimento.Columns("Qtd").Text = TxtQtdItem.Text
        VetorItemAux(GridItensInvestimento.bookmark, 3) = TxtQtdItem.Text
        GridItensInvestimento.Columns("Vl. Unit.").Text = TxtVlUnit.Text
        VetorItemAux(GridItensInvestimento.bookmark, 4) = TxtVlUnit.Text
        GridItensInvestimento.Columns("Total").Text = TxtValorItem.Text
        VetorItemAux(GridItensInvestimento.bookmark, 5) = TxtValorItem.Text
        GridItensInvestimento.Update
    End If
    
    PanItens.Visible = False
    PanItens.Enabled = False
    
    If VetorItem(0, 0) <> Empty Then
        CmdAlteraItens.Enabled = True
        CmdExcluiItens.Enabled = True
        CmdInsereItens.Enabled = True
    Else
        CmdInsereItens.Enabled = True
    End If
    
    GridItensInvestimento.Enabled = True
End Sub

Private Sub CmdConfMemoriaCalculo_Click()
    
    'Testando formato do campo valor manual
    If (Me.txtValorManual.Text) <> "" Then
        If Not IsNumeric(Me.txtValorManual) Then
            MsgBox "Campo valor manual tem que ser numérico!"
            Exit Sub
        End If
    End If
    
    'Inclusão de valor manual para contas que contém memória de cálculo no Plano de Contas
    If Me.TxtMemoriaCalculo.Text <> "" And Me.txtValorManual <> "" Then
        MsgBox "Favor incluir Memória de Cálculo ou Valor Normal!", vbInformation
        Exit Sub
    End If
   
    datContas.Recordset.Update
    
    'se tiver memória de cálculo atualizar campo
    If TxtMemoriaCalculo.Text <> "" Then
        
        'Atualizando o campo de memória de cálculo
        Conexao.Execute _
            "UPDATE #Orcamento SET" & _
            " MemoriaCalculo = '" & TxtMemoriaCalculo.Text & "'" & _
            " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
            
        'Atualizando valor manual para que a fórmula não seja calculada
        Conexao.Execute _
                 "UPDATE #Orcamento SET" & _
                 " ValorManual = '" & FunTrataFloat(txtValorManual.Text) & "'" & _
                 " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"


    ElseIf txtValorManual.Text <> "" Then
        
       'Atualizando o campo valor manual
       If (datContas.Recordset("natureza").Value = 4) Then
         
         Conexao.Execute _
             "UPDATE #Orcamento SET" & _
             " VlOrcado = '" & FunTrataFloat(txtValorManual.Text * -1) & "'" & _
             " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
         
         Conexao.Execute _
                 "UPDATE #Orcamento SET" & _
                 " ValorManual = '" & FunTrataFloat(txtValorManual.Text * -1) & "'" & _
                 " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
            
       Else
        
       Conexao.Execute _
             "UPDATE #Orcamento SET" & _
             " VlOrcado = '" & FunTrataFloat(txtValorManual.Text) & "'" & _
             " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
         
        Conexao.Execute _
                 "UPDATE #Orcamento SET" & _
                 " ValorManual = '" & FunTrataFloat(txtValorManual.Text) & "'" & _
                 " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
        End If
    'Limpando memória de cálculo ou valor manual
    ElseIf TxtMemoriaCalculo.Text = "" And txtValorManual.Text = "" Then
        
        'Limpando o valor orcado
        Conexao.Execute _
             "UPDATE #Orcamento SET" & _
             " VlOrcado = '" & FunTrataFloat(txtValorManual.Text) & "'" & _
             " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
        
        'Limpando o valor manual
        Conexao.Execute _
                 "UPDATE #Orcamento SET" & _
                 " ValorManual = null" & _
                 " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
        
        'Limpando a memória de cálculo
        Conexao.Execute _
            "UPDATE #Orcamento SET" & _
            " MemoriaCalculo = '" & TxtMemoriaCalculo.Text & "'" & _
            " WHERE #Orcamento.CodEstruturado = '" & datContas.Recordset.Fields("CodEstruturado") & "'"
    
    End If
    
     subConectarControleDadosNV datContas, "SELECT * FROM #Orcamento ORDER BY CodEstruturado", Estatico

     Call subCarregarGrid

     PanMemoriaCalculo.Enabled = False
     PanMemoriaCalculo.Visible = False

End Sub

Private Sub CmdExcluiFPItem_Click()
    Dim Cont As Integer
    Dim x As Integer

    GridFormaPagtoItem.Enabled = False

    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão

        '****************Código de subRemoveRegistroVetor********************
        If GridFormaPagtoItem.ApproxCount = 1 And VetorFPItem.UpperBound(1) = 0 Then
            For x = 0 To GridFormaPagtoItem.Columns.Count - 1
                VetorFPItem(0, x) = Empty
            Next
        Else
            'Deleta o registro do vetor maior
            For x = 0 To VetorFPItem.UpperBound(1)
                If x <= VetorFPItem.UpperBound(1) Then
                    If VetorFPItem(x, 4) = GridFormaPagtoItem.Columns("CodItem") Then
                        VetorFPItem.Delete 1, x
                    End If
                End If
            Next
            
            GridFormaPagtoItem.Delete
            If GridFormaPagtoItem.EOF Then
                GridFormaPagtoItem.MoveLast
            End If
        End If
        With GridFormaPagtoItem
            .ReBind
        End With
        '*******************************************************************
       
'       If VetorFPItem(0, 0) <> Empty Then
'         CmdNovo.Enabled = True
'         CmdnAlteraItens.Enabled = True
'         CmdExcluiItens.Enabled = True
'       Else
'         CmdInsereItens.Enabled = True
'       End If
    End If
    
    GridFormaPagtoItem.Enabled = True
End Sub

Private Sub CmdExcluiItens_Click()
    Dim Cont As Integer
    Dim x As Integer

    GridItensInvestimento.Enabled = False
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
       'subRemoveRegistroVetor Vetor, GridItensInvestimento
        '****************Código de subRemoveRegistroVetor********************
        If GridItensInvestimento.ApproxCount = 1 And VetorItem.UpperBound(1) = 0 Then
            For x = 0 To GridItensInvestimento.Columns.Count - 1
                VetorItem(0, x) = Empty
            Next
        Else
            'Deleta o registro do vetor maior
            For x = 0 To VetorItem.UpperBound(1)
                If x <= VetorItem.UpperBound(1) Then
                    If VetorItem(x, 6) = GridItensInvestimento.Columns("CodInternoItem") Then
                        VetorItem.Delete 1, x
                    End If
                End If
            Next
            
            GridItensInvestimento.Delete
            If GridItensInvestimento.EOF Then
                GridItensInvestimento.MoveLast
            End If
        End If
        With GridItensInvestimento
            .ReBind
        End With
        '*******************************************************************
       
       If VetorItem(0, 0) <> Empty Then
         CmdInsereItens.Enabled = True
         CmdAlteraItens.Enabled = True
         CmdExcluiItens.Enabled = True
       Else
         CmdInsereItens.Enabled = True
       End If
    End If
    
    GridItensInvestimento.Enabled = True
End Sub

Private Sub CmdFormaPagtoItem_Click()
    Dim VetorCampos As Variant
    Dim ResAvaliacao As ADODB.Recordset
    Dim Cont As Integer
    Dim x As Integer
    Dim y As Integer
    
    VetorCampos = Array("plco_cd_conta", "fpit_dt_Pagamento", "fpit_vl_Valor", "fpit_vl_Valor", "itin_cd_Codigo")
    
    'Carrega o GridFormaPagto com a forma de pagto do investimento
    '**Sql = "SELECT fpin_dt_Pagamento,fpin_vl_Valor FROM FormaPagtoInvestimento WHERE plco_cd_conta = '" & Chave & "' and orca_nr_Mes = " & Month(DtpDTMovimento.Value) & " and orca_nr_Ano = " & Year(DtpDTMovimento.Value) & " and cere_cd_PCR = '" & DatCrDestino.Recordset.Fields("cere_cd_pcr") & "'"
    'subCarregaVetor Sql, Sql, Vetor, GridFormaPagto
    
    'O trecho de código abaixo, faz parte do módulo genérico - subCarregaVetor
    'Foi incorporado à essa tela por que a chamada a esse método causava um erro
    'de TypeMismatch, onde a causa não foi identificada.
                
    '**************************************************************************
    'PREENCHER O VETOR AUXILIAR (FORMA PAGTO ITENS) COM OS DADOS APENAS DA CONTA SELECIONADA
    '**************************************************************************
    VetorFPItemAux.ReDim 0, 0, 0, GridFormaPagtoItem.Columns.Count - 1
    VetorFPItemAux.Clear
    GridFormaPagtoItem.Array = VetorFPItemAux
    For y = 0 To VetorFPItem.UpperBound(1)
        If VetorFPItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) And VetorFPItem(y, 4) = GridItensInvestimento.Columns("CodInternoItem") Then
            If VetorFPItemAux.UpperBound(1) <> 0 Or VetorFPItemAux(0, 0) <> Empty Then
                '*VetorFPItem.Insert 1, VetorFPItem.UpperBound(1) + 1
                VetorFPItemAux.Insert 1, VetorFPItemAux.UpperBound(1) + 1
            End If
            Cont = VetorFPItemAux.UpperBound(1)
            For x = 0 To GridFormaPagtoItem.Columns.Count - 1
                If VetorFPItem(y, 0) = Empty Or VetorFPItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) Then
                    If VetorCampos(x) <> "" Then
                        subSetaVal VetorFPItemAux, Cont, x, FunNulo(VetorFPItem(y, x))
                    End If
                End If
            Next
        End If
     Next
    GridFormaPagtoItem.ReBind
    GridFormaPagtoItem.MoveFirst
    '***********FIM DO TRECHO DE CÓDIGO QUE PREENCHE O VETOR AUXILIAR**********
    
    XFPItens = "I"
    PanFormaPagtoItem.Enabled = True
    PanFormaPagtoItem.Visible = True
    GridItensInvestimento.Enabled = False
    GridFormaPagtoItem.SetFocus

    If VetorFPItemAux(VetorFPItemAux.UpperBound(1), 0) <> Empty Then
        CmdNovo.Enabled = True
        CmdAlteraFPItem.Enabled = True
        CmdExcluiFPItem.Enabled = True
    Else
        CmdNovo.Enabled = True
        CmdAlteraFPItem.Enabled = False
        CmdExcluiFPItem.Enabled = False
    End If
End Sub

Private Sub CmdInsereItens_Click()
    XItens = "I"
    
    TxtDescricaoItem.Text = ""
    TxtQtdItem.Text = ""
    TxtVlUnit.Text = ""
    TxtValorItem.Text = ""
    
    PanItens.Visible = True
    PanItens.Enabled = True
    
    TxtDescricaoItem.SetFocus
    
    CmdInsereItens.Enabled = False
    CmdAlteraItens.Enabled = False
    CmdExcluiItens.Enabled = False
End Sub

Private Sub CmdInvestimento_Click()
    Dim VetorCampos As Variant
    Dim VetorCamposItens As Variant
    Dim ResAvaliacao As ADODB.Recordset
    Dim Cont As Integer
    Dim x As Integer
    
    VetorCampos = Array("plco_cd_conta", "fpin_dt_Pagamento", "fpin_vl_Valor", "fpin_vl_Valor")
    VetorCamposItens = Array("plco_cd_conta", "itin_dt_Aquisicao", "itin_tx_Descricao", "itin_nr_Qtd", "itin_vl_VlUnitario", "itin_vl_Valor", "itin_vl_Valor")
    'Carrega o GridFormaPagto com a forma de pagto do investimento
    '**Sql = "SELECT fpin_dt_Pagamento,fpin_vl_Valor FROM FormaPagtoInvestimento WHERE plco_cd_conta = '" & Chave & "' and orca_nr_Mes = " & Month(DtpDTMovimento.Value) & " and orca_nr_Ano = " & Year(DtpDTMovimento.Value) & " and cere_cd_PCR = '" & DatCrDestino.Recordset.Fields("cere_cd_pcr") & "'"
    'subCarregaVetor Sql, Sql, Vetor, GridFormaPagto
    
    'O trecho de código abaixo, faz parte do módulo genérico - subCarregaVetor
    'Foi incorporado à essa tela por que a chamada a esse método causava um erro
    'de TypeMismatch, onde a causa não foi identificada.
    
    '*************************Código de Carrega Vetor*************************
    '**SubQOpenRecordset ResAvaliacao, Sql, Estatico
    '**Vetor.ReDim 0, 0, 0, GridFormaPagto.Columns.Count - 1
    '**Vetor.Clear
    '**GridFormaPagto.Array = Vetor
    '**If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        '**ResAvaliacao.MoveFirst
        '**Do While Not ResAvaliacao.EOF
            '**If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
            '**    Vetor.Insert 1, Vetor.UpperBound(1) + 1
            '**End If
            '**Cont = Vetor.UpperBound(1)
            '**For x = 0 To GridFormaPagto.Columns.Count - 1
            '**    If VetorCampos(x) <> "" Then
            '**        subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            '**    End If
            '**Next
            
            '**************************************************************************
            'PREENCHER O VETOR AUXILIAR COM OS DADOS APENAS DA CONTA SELECIONADA
            '**************************************************************************
            Dim y As Integer
            VetorAux.ReDim 0, 0, 0, GridFormaPagto.Columns.Count - 1
            VetorAux.Clear
            GridFormaPagto.Array = VetorAux
            For y = 0 To Vetor.UpperBound(1)
                If Vetor(y, 0) = CStr(datContas.Recordset.Fields("conta")) Then
                    If VetorAux.UpperBound(1) <> 0 Or VetorAux(0, 0) <> Empty Then
                        VetorAux.Insert 1, VetorAux.UpperBound(1) + 1
                    End If
                    Cont = VetorAux.UpperBound(1)
                    For x = 0 To GridFormaPagto.Columns.Count - 1
                        If Vetor(y, 0) = Empty Or Vetor(y, 0) = CStr(datContas.Recordset.Fields("conta")) Then
                            If VetorCampos(x) <> "" Then
                                subSetaVal VetorAux, Cont, x, FunNulo(Vetor(y, x))
                            End If
                        End If
                    Next
                End If
             Next
             GridFormaPagto.ReBind
            '***********FIM DO TRECHO DE CÓDIGO QUE PREENCHE O VETOR AUXILIAR**********
                        
            '**************************************************************************
            'PREENCHER O VETOR AUXILIAR (ITENS) COM OS DADOS APENAS DA CONTA SELECIONADA
            '**************************************************************************

            VetorItemAux.ReDim 0, 0, 0, GridItensInvestimento.Columns.Count - 1
            VetorItemAux.Clear
            GridItensInvestimento.Array = VetorItemAux
            For y = 0 To VetorItem.UpperBound(1)
                If VetorItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) Then
                    If VetorItemAux.UpperBound(1) <> 0 Or VetorItemAux(0, 0) <> Empty Then
                        VetorItemAux.Insert 1, VetorItemAux.UpperBound(1) + 1
                    End If
                    Cont = VetorItemAux.UpperBound(1)
                    For x = 0 To GridItensInvestimento.Columns.Count - 1
                        If VetorItem(y, 0) = Empty Or VetorItem(y, 0) = CStr(datContas.Recordset.Fields("conta")) Then
                            If VetorCamposItens(x) <> "" Then
                                subSetaVal VetorItemAux, Cont, x, FunNulo(VetorItem(y, x))
                            End If
                        End If
                    Next
                End If
            Next
            'GridItensInvestimento.Array = VetorItemAux
            GridItensInvestimento.ReBind

            '***********FIM DO TRECHO DE CÓDIGO QUE PREENCHE O VETOR AUXILIAR**********
            
            'Cont = 0
            'For x = 0 To Vetor.UpperBound(1)
            '    If Vetor(x, 0) = Empty Then
            '        GridFormaPagto.bookmark = Cont
            '        GridFormaPagto.Columns("Codigo").Text = Vetor(x, 0)
            '        GridFormaPagto.Columns("Vencimento").Text = Format(Vetor(x, 1))
            '        GridFormaPagto.Columns("Valor").Text = Vetor(x, 2)
            '        GridFormaPagto.Update
            '        Cont = Cont + 1
            '    ElseIf Vetor(x, 0) = CStr(datContas.Recordset.Fields("conta")) Then
            '        GridFormaPagto.bookmark = Cont
            '        GridFormaPagto.Columns("Codigo").Text = Vetor(x, 0)
            '        GridFormaPagto.Columns("Vencimento").Text = Format(Vetor(x, 1))
            '        GridFormaPagto.Columns("Valor").Text = Vetor(x, 2)
            '        GridFormaPagto.Refresh
            '        Cont = Cont + 1
            '        'subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            '    End If
            'Next
            
            '**ResAvaliacao.MoveNext
        '**Loop
    '**End If
    '**GridFormaPagto.ReBind
    '**ResAvaliacao.Close
    '*************************************************************************

    'Investimento
    TxtDepreciacao.Text = FunNulo(datContas.Recordset.Fields("TxDepreciacao"))
    TxtVlDepreciacao.Text = FunNulo(datContas.Recordset.Fields("VlDepreciacao"))
    
    If Trim(datContas.Recordset.Fields("Classificacao")) = "I" Then
        FraDepreciacao.Enabled = True
    Else
        FraDepreciacao.Enabled = False
    End If
        
    If Trim(GrdItens.Columns("Classificacao")) = "I" Then
        TabFormaPagto.TabEnabled(1) = False
        TabFormaPagto.TabEnabled(0) = True
    ElseIf GrdItens.Columns("BaseCaixa") = "S" Then
        TabFormaPagto.TabEnabled(1) = True
        TabFormaPagto.TabEnabled(0) = False
    End If
    
    PanTipo.Visible = True
    
End Sub

Private Sub CmdLimpar_Click()
  CboPlanoContas.BoundText = 0
  CboPlanoContas.Text = ""
  Mskconta = ""
End Sub

Private Sub CmdNovo_Click()
'    PanFormaPagtoItem2.Enabled = True
'    PanFormaPagtoItem2.Visible = True
'
'    'Prepara para o novo registro
'    VetorFPItem.Insert 1, VetorFPItem.UpperBound(1) + 1
'    VetorFPItemAux.Insert 1, VetorFPItemAux.UpperBound(1) + 1
'    GridFormaPagtoItem.MoveNext
'
'    CmdNovo.Enabled = False
'    CmdConfFormaPagtoItem.Enabled = True
'
'    XFPItens = "I"
    
    XFPItens = "I"
    
    DtpVencimentoItem.Value = Format(Now, "MM/yyyy")
    TxtValorFPItem.Text = ""
    
    PanFormaPagtoItem2.Enabled = True
    PanFormaPagtoItem2.Visible = True
    
    TxtValorFPItem.SetFocus
    
    CmdNovo.Enabled = False
    CmdAlteraFPItem.Enabled = False
    CmdExcluiFPagto.Enabled = False
    
End Sub

Private Sub CmdRetFormaPagto_Click()
     
    PanFormaPagtoItem.Visible = False
    PanFormaPagtoItem.Enabled = False
       
    GridItensInvestimento.Enabled = True
    
End Sub

Private Sub CmdRetFormaPagtoItem_Click()
     
    PanFormaPagtoItem2.Visible = False
    PanFormaPagtoItem2.Enabled = False
       
    XItens = ""
    GridFormaPagtoItem.Enabled = True
    
    If VetorFPItem(0, 0) <> Empty Then
        CmdNovo.Enabled = True
        CmdAlteraFPItem.Enabled = True
        CmdExcluiFPagto.Enabled = True
    Else
        CmdNovo.Enabled = True
        CmdAlteraFPItem.Enabled = False
        CmdExcluiFPagto.Enabled = False
    End If
    
End Sub

Private Sub CmdRetMemoriaCalculo_Click()
    PanMemoriaCalculo.Enabled = False
    PanMemoriaCalculo.Visible = False
End Sub

Private Sub CmdRetornaItens_Click()
    PanItens.Visible = False
    PanItens.Enabled = False
       
    XItens = ""
    GridItensInvestimento.Enabled = True
    
    If VetorItem(0, 0) <> Empty Then
       CmdAlteraItens.Enabled = True
       CmdExcluiItens.Enabled = True
       CmdInsereItens.Enabled = True
    Else
       CmdAlteraItens.Enabled = False
       CmdExcluiItens.Enabled = False
       CmdInsereItens.Enabled = True
    End If
End Sub

Private Sub Command1_Click()

End Sub

Private Sub GrdItens_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid70.StyleDisp)
    Dim XLV_BOOKMARK As Variant
    
    'XLV_BOOKMARK = datContas.Recordset.bookmark
     
    'datContas.Recordset.MoveFirst
    
    'GrdItens.bookmark = RowIndex + 1

    'If GrdItens.Columns("Tipo") = "A" Then
    '    datContas.Recordset.Find "codEstruturado =" & GrdItens.Columns("Código Estruturado")
    '    If Not IsNull(datContas.Recordset.Fields("MemoriaCalculo")) Then
    '        CellTip = datContas.Recordset.Fields("MemoriaCalculo")
    '    Else
    '        CellTip = ""
    '    End If
    'Else
    '    CellTip = ""
    'End If
    
    'datContas.Recordset.bookmark = XLV_BOOKMARK
    'GrdItens.bookmark = XLV_BOOKMARK
    
    If RowIndex >= 0 Then
        CellTip = DescCol.CellText(GrdItens.RowBookmark(RowIndex))
    End If
    
End Sub

Private Sub GrdItens_FetchRowStyle(ByVal Split As Integer, bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
  If GrdItens.Columns("Tipo").CellValue(bookmark) = "A" Then
    RowStyle.ForeColor = vbBlue
  End If
  If GrdItens.Columns("MemoriaCalculo").CellValue(bookmark) <> "" Or ((Me.GrdItens.Columns("ValorManual").CellValue(bookmark) <> 0 And Not IsNull(datContas.Recordset("formula").Value))) Then
    RowStyle.Font.Bold = True
  End If
End Sub

Private Sub GrdItens_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then
        
        'Mostrar pan apenas para contas analíticas
        If (GrdItens.Columns("Tipo") = "A") Then
            'Abrir a Memória de cálculo apenas para contas analíticas
            PanMemoriaCalculo.Enabled = True
            PanMemoriaCalculo.Visible = True
        End If
            
        'Mostrar valor manual somente quando a conta tiver fórmula
        If (GrdItens.Columns("Tipo") = "A") And (datContas.Recordset("formula").Value) <> "" Then
            Me.txtValorManual.Visible = True
            Me.lblValorManual.Visible = True
            Me.TxtMemoriaCalculo.Height = 450
        ElseIf (GrdItens.Columns("Tipo") = "A") And ((datContas.Recordset("formula").Value) = "" Or IsNull(datContas.Recordset("formula").Value)) Then
            Me.txtValorManual.Visible = False
            Me.lblValorManual.Visible = False
            Me.TxtMemoriaCalculo.Height = 1170
        End If
        
        'Preenchendo o campo de memória de cálculo
        If IsNull(datContas.Recordset.Fields("MemoriaCalculo")) Or datContas.Recordset.Fields("MemoriaCalculo") = "" Then
            
            TxtMemoriaCalculo.Text = ""
            
            'Preenchendo Valor Manual
            If IsNull(datContas.Recordset.Fields("ValorManual")) Or datContas.Recordset.Fields("ValorManual") = "" Then
                Me.txtValorManual.Text = ""
            ElseIf datContas.Recordset.Fields("ValorManual") <> "" Then 'And (datContas.Recordset("formula").Value) <> "" Then
                If datContas.Recordset.Fields("natureza") = 4 Then
                    Me.txtValorManual.Text = datContas.Recordset.Fields("ValorManual") * -1
                Else
                    Me.txtValorManual.Text = datContas.Recordset.Fields("ValorManual")
                End If
            End If
        
        Else
            TxtMemoriaCalculo.Text = datContas.Recordset.Fields("MemoriaCalculo")
            Me.txtValorManual.Text = ""
        End If
                
    End If
End Sub

Private Sub GridFormaPagtoItem_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    If GridFormaPagtoItem.Columns("Valor") <> "" Then
        XFPItens = "A"
        CmdConfFormaPagtoItem.Enabled = True
        CmdNovo.Enabled = False
    End If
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



Private Sub txtAdministracao_LostFocus()
  If IsNumeric(txtAdministracao.Text) Then
        txtAdministracao.Text = Format$(txtAdministracao.Text, "##,##0.00")
        
        Dim XLO_RSORC As ADODB.Recordset
        SubQOpenRecordset XLO_RSORC, "SELECT sum(VlOrcado) AS TOTAL FROM #Orcamento WHERE Tipo = 'A'", Estatico
        While Not XLO_RSORC.EOF
            LblValorTotal.Caption = Format$(CDbl(XLO_RSORC!Total) + CDbl(txtAdministracao.Text), "##,##0.00")
            XLO_RSORC.MoveNext
        Wend
        XLO_RSORC.Close
    Else
        txtAdministracao.Text = ""
    End If
End Sub

Private Sub TxtDepreciacao_LostFocus()
    If IsNumeric(TxtDepreciacao.Text) Then
        TxtDepreciacao.Text = Format$(TxtDepreciacao.Text, "##,##0.00")
    Else
        TxtDepreciacao.Text = ""
    End If
End Sub

Private Sub TxtQtdItem_LostFocus()
    If IsNumeric(TxtQtdItem.Text) And IsNumeric(TxtVlUnit.Text) Then
        TxtValorItem.Text = Format((CDbl(TxtQtdItem.Text) * CDbl(TxtVlUnit.Text)), "standard")
    End If
End Sub

Private Sub TxtValorItem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtValorItem_LostFocus()
    If IsNumeric(TxtValorItem.Text) Then
        TxtValorItem.Text = Format$(TxtValorItem.Text, "##,##0.00")
    Else
        TxtValorItem.Text = ""
    End If
End Sub

Private Sub TxtValorPagto_LostFocus()
    If IsNumeric(TxtValorPagto.Text) Then
        TxtValorPagto.Text = Format$(TxtValorPagto.Text, "##,##0.00")
    Else
        TxtValorPagto.Text = ""
    End If
End Sub

Private Sub TxtVlDepreciacao_LostFocus()
    If IsNumeric(TxtVlDepreciacao.Text) Then
        TxtVlDepreciacao.Text = Format$(TxtVlDepreciacao.Text, "##,##0.00")
    Else
        TxtVlDepreciacao.Text = ""
    End If
End Sub


Private Sub CmdSairFPagto_Click()
    panFormaPagto.Visible = False
    panFormaPagto.Enabled = False
       
    XFormaPagto = ""
    GridFormaPagto.Enabled = True
    
    If Vetor(0, 0) <> Empty Then
       CmdAlteraFPagto.Enabled = True
       CmdExcluiFPagto.Enabled = True
       CmdInsereFPagto.Enabled = True
    Else
       CmdAlteraFPagto.Enabled = False
       CmdExcluiFPagto.Enabled = False
       CmdInsereFPagto.Enabled = True
    End If
End Sub

Private Sub CmdExcluiFPagto_Click()
    Dim Cont As Integer
    Dim x As Integer

    GridFormaPagto.Enabled = False
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
       'subRemoveRegistroVetor Vetor, GridFormaPagto
        '****************Código de subRemoveRegistroVetor********************
        If GridFormaPagto.ApproxCount = 1 And Vetor.UpperBound(1) = 0 Then
            For x = 0 To GridFormaPagto.Columns.Count - 1
                Vetor(0, x) = Empty
            Next
            GridFormaPagto.Delete
        Else
            'Deleta o registro do vetor maior
            For x = 0 To Vetor.UpperBound(1)
                If x <= Vetor.UpperBound(1) Then
                    If Vetor(x, 3) = GridFormaPagto.Columns("CodInterno") Then
                        Vetor.Delete 1, x
                    End If
                End If
            Next
            
            GridFormaPagto.Delete
            If GridFormaPagto.EOF Then
                GridFormaPagto.MoveLast
            End If
        End If
        With GridFormaPagto
            .ReBind
        End With
        '*******************************************************************
       
       If Vetor(0, 0) <> Empty Then
         CmdInsereFPagto.Enabled = True
         CmdAlteraFPagto.Enabled = True
         CmdExcluiFPagto.Enabled = True
       Else
         CmdInsereFPagto.Enabled = True
       End If
       GridFormaPagto.Enabled = True
    End If
End Sub

Private Sub CmdInsereFPagto_Click()
        
    XFormaPagto = "I"
    
    DtpVencimento.Value = Format(Date, "dd/MM/yyyy")
    TxtValorPagto.Text = ""
    
    panFormaPagto.Visible = True
    panFormaPagto.Enabled = True
    
    TxtValorPagto.SetFocus
    
    CmdInsereFPagto.Enabled = False
    CmdAlteraFPagto.Enabled = False
    CmdExcluiFPagto.Enabled = False
    
End Sub



Private Sub CmdAlteraFPagto_Click()
    
    XFormaPagto = "A"
    
    DtpVencimento.Value = GridFormaPagto.Columns("Vencimento").Text
    TxtValorPagto.Text = GridFormaPagto.Columns("Valor").Text
    
    If IsDate(GridFormaPagto.Columns("Vencimento")) Then
        DtpVencimento.Value = Format(GridFormaPagto.Columns("Vencimento").Text, "dd/mm/yyyy")
    End If
    
    TxtValorPagto.Text = Format(GridFormaPagto.Columns("Valor").Text, "standard")
    
    panFormaPagto.Visible = True
    panFormaPagto.Enabled = True
    
    TxtValorPagto.SetFocus
    
    CmdInsereFPagto.Enabled = False
    CmdAlteraFPagto.Enabled = False
    CmdExcluiFPagto.Enabled = False
    
End Sub

Private Sub CmdConfirmaFPagto_Click()
    Dim Cont As Integer
    Dim ContAux As Integer
    Dim x As Integer
    Dim VetorCampos As Variant

    If FunObrigatorioTXT(TxtValorPagto, "Valor do pagamento é obrigatório!") Then
        TxtValorPagto.SetFocus
        Exit Sub
    End If
    
    If XFormaPagto = "I" Then
        'subInsereRegistroVetor Array(Format(DtpVencimento.Value, "dd/mm/yyyy"), TxtValorPagto.Text), Vetor, GridFormaPagto
                
        'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do GridFormaPagto
        'Vetor - vetor que será preenchido
        'GridFormaPagto - GridFormaPagto que será preenchido
        XLL_CODINTERNO = XLL_CODINTERNO + 1
        VetorCampos = Array(datContas.Recordset.Fields("conta"), Format(DtpVencimento.Value, "dd/mm/yyyy"), TxtValorPagto.Text, XLL_CODINTERNO)
    
        If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
            Vetor.Insert 1, Vetor.UpperBound(1) + 1
            If VetorAux.UpperBound(1) <> 0 Or VetorAux(0, 0) <> Empty Then
                VetorAux.Insert 1, VetorAux.UpperBound(1) + 1
            End If
            GridFormaPagto.MoveNext
        End If
        Cont = Vetor.UpperBound(1)
        ContAux = VetorAux.UpperBound(1)
        For x = 0 To GridFormaPagto.Columns.Count - 1
            subSetaVal Vetor, Cont, x, FunNulo(VetorCampos(x))
            subSetaVal VetorAux, ContAux, x, FunNulo(VetorCampos(x))
            GridFormaPagto.Columns(x).Text = VetorCampos(x)
            'GridFormaPagto.Update
        Next
        With GridFormaPagto
            .ReBind
        End With
    ElseIf XFormaPagto = "A" Then
        Dim y As Integer
            
        For y = 0 To Vetor.UpperBound(1)
            'If Vetor(Y, 0) = CStr(datContas.Recordset.Fields("conta")) And Month(Vetor(Y, 1)) = Month(DtpVencimento.Value) And Year(Vetor(Y, 1)) = Year(DtpVencimento.Value) Then
            If Vetor(y, 0) = CStr(datContas.Recordset.Fields("conta")) And Vetor(y, 3) = VetorAux(GridFormaPagto.bookmark, 3) Then
                Vetor(y, 1) = DtpVencimento.Value
                Vetor(y, 2) = TxtValorPagto.Text
            End If
        Next
            
        GridFormaPagto.Columns("Vencimento").Text = Format(DtpVencimento.Value, "dd/MM/yyyy")
        'Vetor(GridFormaPagto.bookmark, 1) = Format(DtpVencimento.Value, "dd/MM/yyyy")
        VetorAux(GridFormaPagto.bookmark, 1) = Format(DtpVencimento.Value, "dd/MM/yyyy")
        GridFormaPagto.Columns("Valor").Text = TxtValorPagto.Text
        'Vetor(GridFormaPagto.bookmark, 2) = TxtValorPagto.Text
        VetorAux(GridFormaPagto.bookmark, 2) = TxtValorPagto.Text
        GridFormaPagto.Update
    End If
    
    panFormaPagto.Visible = False
    panFormaPagto.Enabled = False
    
    If Vetor(0, 0) <> Empty Then
        CmdAlteraFPagto.Enabled = True
        CmdExcluiFPagto.Enabled = True
        CmdInsereFPagto.Enabled = True
    Else
        CmdInsereFPagto.Enabled = True
    End If
    
    GridFormaPagto.Enabled = True
End Sub

Private Sub Form_Load()
    Dim XLO_CHECK As ADODB.Recordset
    Dim XLT_SQL As String
    
    Set DescCol = GrdItens.Columns("MemoriaCalculo")
    
    Set Formulario = Me
  
    'Carrega o combo de centro de custos
    If Left(PEmpresa, 10) = "QUALIDADOS" Then
        If Not FunVerifica_Permissao_SemMsg("TelaOrcamento", "1") Then
            XGT_SQL = _
                "SELECT centroresultados.*, (cere_cd_estruturado + ' - ' + cere_tx_descricao) as descricao FROM CentroResultados " & _
                "WHERE empr_cd_empresa=" & PCodEmpresa & _
                "  AND cere_tx_tipo = 'A' " & _
                "  AND func_cd_gestor = " & CStr(func_cd_operador) & " " & _
                "ORDER BY cere_cd_estruturado"
        Else
        
            XGT_SQL = _
                "SELECT centroresultados.*, (cere_cd_estruturado + ' - ' + cere_tx_descricao) as descricao FROM CentroResultados " & _
                "WHERE empr_cd_empresa=" & PCodEmpresa & _
                "  AND cere_tx_tipo = 'A' " & _
                "ORDER BY cere_cd_estruturado"
        End If
        
    Else
        If Not FunVerifica_Permissao_SemMsg("TelaOrcamento", "1") Then
            XGT_SQL = _
            "SELECT centroresultados.*, cere_tx_descricao as descricao FROM CentroResultados " & _
            "WHERE empr_cd_empresa=" & PCodEmpresa & _
            "  AND cere_tx_tipo = 'A' " & _
            "  AND func_cd_gestor = " & CStr(func_cd_operador) & " " & _
            "ORDER BY cere_tx_Descricao"
        Else
            XGT_SQL = _
            "SELECT centroresultados.*, cere_tx_descricao as descricao FROM CentroResultados " & _
            "WHERE empr_cd_empresa=" & PCodEmpresa & _
            "  AND cere_tx_tipo = 'A' " & _
            "ORDER BY cere_tx_Descricao"
        End If
    End If
    subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
    subConectarControleDadosNV DatContaDepreciacao, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
     
    If XInserir = "I" Then
        'Prepara para inclusão
        DtpDTMovimento.Value = Date
        LblRevisao.Caption = "0"
        XFT_ULTREVISAO = "S"
        
        With XGO_ORCAMENTO
            .Ano = 0
            .Mes = 0
            .PCR = 0
            .Revisao = LblRevisao
        End With
    ElseIf XInserir = "C" Then
        XFT_ULTREVISAO = "S"
        
        DtpDTMovimento.Value = DateSerial(XGO_ORCAMENTO.Ano, XGO_ORCAMENTO.Mes, 1)
        CboCrDestino.BoundText = XGO_ORCAMENTO.PCR
    ElseIf XInserir = "A" Or XInserir = "R" Then
        DtpDTMovimento.Value = DateSerial(XGO_ORCAMENTO.Ano, XGO_ORCAMENTO.Mes, 1)
        LblRevisao.Caption = XGO_ORCAMENTO.Revisao
        CboCrDestino.BoundText = XGO_ORCAMENTO.PCR
        
        CmdItens_Click
        If XInserir = "R" Then
            XGT_SQL = _
                "SELECT (orca_nr_revisao + 1) AS Revisao " & _
                "FROM Orcamento " & _
                "WHERE orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
                "  AND orca_nr_mes = " & XGO_ORCAMENTO.Mes & _
                "  AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'"
            SubQOpenRecordset XLO_CHECK, XGT_SQL, Dinamico
            If Not XLO_CHECK.EOF Then
                LblRevisao.Caption = XLO_CHECK("Revisao").Value
            Else
                LblRevisao.Caption = 0
            End If
            XFT_ULTREVISAO = "S"
            XLO_CHECK.Close
            XInserir = "I"
        'Alterando
        ElseIf XInserir = "A" Then
            XGT_SQL = _
            "SELECT orca_tx_UltRevisao, orca_vl_administracao " & _
            " FROM Orcamento " & _
            " WHERE orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
            " AND orca_nr_mes = " & XGO_ORCAMENTO.Mes & _
            " AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "' " & _
            " AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao
            SubQOpenRecordset XLO_CHECK, XGT_SQL, Dinamico
            If Not XLO_CHECK.EOF Then
                XFT_ULTREVISAO = XLO_CHECK!orca_tx_UltRevisao
                txtAdministracao.Text = Format$(XLO_CHECK!orca_vl_administracao, "##,##0.00")
            End If
            LblValorTotal.Caption = CDbl(LblValorTotal.Caption) + CDbl(IIf(IsNull(XLO_CHECK!orca_vl_administracao), 0, XLO_CHECK!orca_vl_administracao))
        End If
    End If
    
    '***************************Código de Carrega Vetor***************************
    '***Carrega vetor com todos as formas de pagto para esse CR nesse mês e ano***
    '*****************************************************************************
    'O trecho de código abaixo, faz parte do módulo genérico - subCarregaVetor
    'Foi incorporado à essa tela por que a chamada a esse método causava um erro
    'de TypeMismatch, onde a causa não foi identificada.
    Dim VetorCampos As Variant
    Dim ResAvaliacao As ADODB.Recordset
    Dim Cont As Integer
    Dim x As Integer
    
    VetorCampos = Array("plco_cd_conta", "fpin_dt_Pagamento", "fpin_vl_Valor", "fpin_cd_Codigo")
    
    Sql = "SELECT max(fpin_cd_Codigo) AS Codigo FROM FormaPagtoInvestimento WHERE orca_nr_Mes = " & XGO_ORCAMENTO.Mes & " and orca_nr_Ano = " & XGO_ORCAMENTO.Ano & " and cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'"
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    If Not IsNull(ResAvaliacao!Codigo) Then
        XLL_CODINTERNO = ResAvaliacao!Codigo
    End If
    ResAvaliacao.Close
    Set ResAvaliacao = Nothing
      
    Sql = "SELECT plco_cd_conta,fpin_dt_Pagamento,fpin_vl_Valor, fpin_cd_Codigo FROM FormaPagtoInvestimento WHERE orca_nr_Mes = " & XGO_ORCAMENTO.Mes & " and orca_nr_Ano = " & XGO_ORCAMENTO.Ano & " and cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'  AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & "  ORDER BY plco_cd_conta,fpin_dt_Pagamento"

    '*************************Código de Carrega Vetor*************************
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    Vetor.ReDim 0, 0, 0, GridFormaPagto.Columns.Count - 1
    Vetor.Clear
    
    VetorAux.ReDim 0, 0, 0, GridFormaPagto.Columns.Count - 1
    VetorAux.Clear
            
    'GridFormaPagto.Array = Vetor
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
                
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To GridFormaPagto.Columns.Count - 1
                If VetorCampos(x) <> "" Then
                    subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
                End If
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    'GridFormaPagto.ReBind
    ResAvaliacao.Close
    '*************************************************************************
        
    '***************************Código de Carrega Vetor (ITENS)***************************
    '***Carrega vetor com todos as formas de pagto para esse CR nesse mês e ano***
    '*****************************************************************************
    'O trecho de código abaixo, faz parte do módulo genérico - subCarregaVetor
    'Foi incorporado à essa tela por que a chamada a esse método causava um erro
    'de TypeMismatch, onde a causa não foi identificada.
    
    VetorCampos = Array("plco_cd_conta", "itin_dt_Aquisicao", "itin_tx_Descricao", "itin_nr_Qtd", "itin_vl_vlUnitario", "itin_vl_Valor", "itin_cd_Codigo")
    
    Sql = "SELECT max(itin_cd_Codigo) AS Codigo FROM ItensInvestimento WHERE orca_nr_Mes = " & XGO_ORCAMENTO.Mes & " and orca_nr_Ano = " & XGO_ORCAMENTO.Ano & " and cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'"
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    If Not IsNull(ResAvaliacao!Codigo) Then
        XLL_CODINTERNOITEM = ResAvaliacao!Codigo
    End If
    ResAvaliacao.Close
    Set ResAvaliacao = Nothing
      
    Sql = "SELECT plco_cd_conta,itin_dt_Aquisicao,itin_tx_Descricao,itin_nr_Qtd,itin_vl_VlUnitario,itin_vl_Valor,itin_cd_Codigo FROM ItensInvestimento WHERE orca_nr_Mes = " & XGO_ORCAMENTO.Mes & " and orca_nr_Ano = " & XGO_ORCAMENTO.Ano & " and cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'  AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & "  ORDER BY plco_cd_conta"
    
    '*************************Código de Carrega Vetor*************************
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    VetorItem.ReDim 0, 0, 0, GridItensInvestimento.Columns.Count - 1
    VetorItem.Clear
    
    VetorItemAux.ReDim 0, 0, 0, GridItensInvestimento.Columns.Count - 1
    VetorItemAux.Clear
            
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
                
        Do While Not ResAvaliacao.EOF
            If VetorItem.UpperBound(1) <> 0 Or VetorItem(0, 0) <> Empty Then
                VetorItem.Insert 1, VetorItem.UpperBound(1) + 1
            End If
            Cont = VetorItem.UpperBound(1)
            For x = 0 To GridItensInvestimento.Columns.Count - 1
                If VetorCampos(x) <> "" Then
                    subSetaVal VetorItem, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
                End If
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    ResAvaliacao.Close
    '*************************************************************************
    
    '***************************Código de Carrega Vetor (FORMA PAGTO DE ITENS)***************************
    '***Carrega vetor com todos as formas de pagto de itens para esse CR nesse mês e ano***
    '****************************************************************************************************
    'O trecho de código abaixo, faz parte do módulo genérico - subCarregaVetor
    'Foi incorporado à essa tela por que a chamada a esse método causava um erro
    'de TypeMismatch, onde a causa não foi identificada.
    
    VetorCampos = Array("plco_cd_conta", "fpit_dt_Pagamento", "fpit_vl_Valor", "fpit_cd_Codigo", "itin_cd_Codigo")
    
    Sql = "SELECT max(fpit_cd_codigo) AS Codigo FROM FormaPagtoItens "
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    If Not IsNull(ResAvaliacao!Codigo) Then
        XLL_CODINTERNOFPITEM = ResAvaliacao!Codigo
    End If
    ResAvaliacao.Close
    Set ResAvaliacao = Nothing

    Sql = "SELECT plco_cd_conta,fpit_dt_Pagamento,fpit_vl_valor,fpit_cd_Codigo,itin_cd_Codigo FROM ConsORCFormaPagtoItens WHERE orca_nr_Mes = " & XGO_ORCAMENTO.Mes & " and orca_nr_Ano = " & XGO_ORCAMENTO.Ano & " and cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "' AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & " ORDER BY plco_cd_conta"
    
    '*************************Código de Carrega Vetor*************************
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    VetorFPItem.ReDim 0, 0, 0, GridFormaPagtoItem.Columns.Count - 1
    VetorFPItem.Clear
    
    VetorFPItemAux.ReDim 0, 0, 0, GridFormaPagtoItem.Columns.Count - 1
    VetorFPItemAux.Clear
            
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
                
        Do While Not ResAvaliacao.EOF
            If VetorFPItem.UpperBound(1) <> 0 Or VetorFPItem(0, 0) <> Empty Then
                VetorFPItem.Insert 1, VetorFPItem.UpperBound(1) + 1
            End If
            Cont = VetorFPItem.UpperBound(1)
            For x = 0 To GridFormaPagtoItem.Columns.Count - 1
                If VetorCampos(x) <> "" Then
                    subSetaVal VetorFPItem, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
                End If
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    ResAvaliacao.Close
    '*************************************************************************
    
End Sub


Private Sub subPreencheOrcamento()
  Dim XLT_SQL As String
  
  'Cria a tabela temporária com os orcamentos
  XLT_SQL = _
    "CREATE TABLE #Orcamento (" & _
    "  Conta             INT," & _
    "  CodReduzido       VARCHAR(7)," & _
    "  CodEstruturado    VARCHAR(30)," & _
    "  CodEstruturadoSM  VARCHAR(20)," & _
    "  Descricao         VARCHAR(120)," & _
    "  Nivel             INT," & _
    "  Tipo              CHAR(1)," & _
    "  Natureza          INT," & _
    "  Orcamento         CHAR(1)," & _
    "  CodEmpresa        INT," & _
    "  VlOrcado          DECIMAL(18,2)," & _
    "  Formula           VARCHAR(250)," & _
    "  BaseCaixa         CHAR(1)," & _
    "  Classificacao     CHAR(3)," & _
    "  TxDepreciacao     DECIMAL(18,2)," & _
    "  VlDepreciacao     DECIMAL(18,2)," & _
    "  MemoriaCalculo    VARCHAR(150)," & _
    "  ValorManual       DECIMAL(18,2)" & _
    ")"
  Conexao.Execute XLT_SQL
  
  'Preenche a tabela com as contas contábeis e seus valores analíticos
  XLT_SQL = _
    "INSERT #Orcamento (" & _
    "    Conta," & _
    "    CodReduzido," & _
    "    CodEstruturado," & _
    "    CodEstruturadoSM," & _
    "    Descricao," & _
    "    Nivel," & _
    "    Tipo," & _
    "    Natureza," & _
    "    Orcamento," & _
    "    CodEmpresa," & _
    "    VlOrcado," & _
    "    Formula," & _
    "    BaseCaixa," & _
    "    Classificacao," & _
    "    TxDepreciacao," & _
    "    VlDepreciacao," & _
    "    MemoriaCalculo," & _
    "    ValorManual" & _
    "  )"
  XLT_SQL = XLT_SQL & _
    "  SELECT" & _
    "    plco_cd_Conta," & _
    "    plco_cd_CodReduzido," & _
    "    plco_cd_Estruturado," & _
    "    plco_cd_EstrutSM," & _
    "    plco_tx_DescContabil," & _
    "    plco_cd_UltNivel," & _
    "    plco_tx_Tipo," & _
    "    natu_cd_natureza," & _
    "    plco_tx_Orcamento," & _
    "    empr_cd_empresa," & _
    "    VlOrcado = (" & _
    "      SELECT IsNull(Sum(orca_vl_valor), 0)" & _
    "      FROM Orcamento" & _
    "      WHERE Orcamento.plco_cd_conta = PlanoContas.plco_cd_conta" & _
    "        AND Orcamento.orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
    "        AND Orcamento.orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
    "        AND Orcamento.orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & _
    "        AND Orcamento.cere_cd_PCR = " & XGO_ORCAMENTO.PCR & _
    "    )," & _
    "    plco_tx_formula," & _
    "    plco_bl_BaseCaixa, plco_tx_classificacao,"
    
  XLT_SQL = XLT_SQL & _
    "    TxDepreciacao = (" & _
    "      SELECT orca_vl_TxDepreciacao FROM Orcamento" & _
    "      WHERE Orcamento.plco_cd_conta = PlanoContas.plco_cd_conta" & _
    "        AND Orcamento.orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
    "        AND Orcamento.orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
    "        AND Orcamento.orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & _
    "        AND Orcamento.cere_cd_PCR = " & XGO_ORCAMENTO.PCR & _
    "    )," & _
    "    VlDepreciacao = (" & _
    "      SELECT orca_vl_VlDepreciacao FROM Orcamento" & _
    "      WHERE Orcamento.plco_cd_conta = PlanoContas.plco_cd_conta" & _
    "        AND Orcamento.orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
    "        AND Orcamento.orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
    "        AND Orcamento.orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & _
    "        AND Orcamento.cere_cd_PCR = " & XGO_ORCAMENTO.PCR & _
    "    )," & _
    "    orca_tx_MemoriaCalculo = (" & _
    "      SELECT orca_tx_MemoriaCalculo FROM Orcamento" & _
    "      WHERE Orcamento.plco_cd_conta = PlanoContas.plco_cd_conta" & _
    "        AND Orcamento.orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
    "        AND Orcamento.orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
    "        AND Orcamento.orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & _
    "        AND Orcamento.cere_cd_PCR = " & XGO_ORCAMENTO.PCR & _
    "), "
    
    
   XLT_SQL = XLT_SQL & _
    "       ValorManual = (" & _
    "      SELECT Sum(orca_vl_valormanual)" & _
    "      FROM Orcamento" & _
    "      WHERE Orcamento.plco_cd_conta = PlanoContas.plco_cd_conta" & _
    "        AND Orcamento.orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
    "        AND Orcamento.orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
    "        AND Orcamento.orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & _
    "        AND Orcamento.cere_cd_PCR = " & XGO_ORCAMENTO.PCR & _
    "    )"

 ' XLT_SQL = XLT_SQL & _
    "  FROM PlanoContas" & _
    "  WHERE empr_cd_empresa = " & PCodEmpresa & _
    "    AND (natu_cd_natureza = 3 OR natu_cd_natureza = 4 )" & _
    "    AND (plco_tx_orcamento = 'S' OR plco_tx_tipo = 'S') "
  XLT_SQL = XLT_SQL & _
    "  FROM PlanoContas" & _
    "  WHERE empr_cd_empresa = " & PCodEmpresa & _
    "    AND (natu_cd_natureza = 3 OR natu_cd_natureza = 4 OR plco_tx_classificacao = 'I')" & _
    "    AND (plco_tx_orcamento = 'S' OR plco_tx_tipo = 'S') "

  Conexao.Execute XLT_SQL
  
End Sub


Private Sub subCalculaValoresSinteticos()
  'Preenche os valores sintéticos das contas contábeis
  Conexao.Execute _
    "UPDATE #Orcamento SET" & _
    "  VlOrcado = (" & _
    "    SELECT Sum(r.VlOrcado)" & _
    "    FROM #Orcamento AS r" & _
    "    WHERE r.CodEstruturadoSM LIKE (#Orcamento.CodEstruturadoSM + '%')" & _
    "      AND r.Tipo = 'A'" & _
    "  )" & _
    "WHERE #Orcamento.Tipo = 'S'"
End Sub

Function funChecarCampos() As Boolean
  Dim XLT_SQL As String
  
  On Error GoTo Erro
  
  If CboCrDestino.Text = "" Then
    MsgBox "O Centro de Custo para o qual foi elaborado o orçamento deve ser definido", _
      vbInformation + vbOKOnly, "ATENÇÃO"
    CboCrDestino.SetFocus
    funChecarCampos = False
    Exit Function
  End If
  If Not funChecarOrcamento Then
    funChecarCampos = False
    Exit Function
  End If
  
  funChecarCampos = True
  Exit Function
  
Erro:
  funChecarCampos = False
End Function

Function funChecarOrcamento() As Boolean
  Dim XLT_SQL As String
  Dim XLO_ITEM As ADODB.Recordset

  If XInserir = "I" Or XInserir = "C" Then
    XLT_SQL = _
      "SELECT * FROM Orcamento WHERE " & _
      "  orca_nr_Ano = " & Format(DtpDTMovimento.Value, "yyyy") & " AND " & _
      "  orca_nr_mes = " & Format(DtpDTMovimento.Value, "MM") & " AND " & _
      "  orca_nr_Revisao = " & LblRevisao.Caption & " AND " & _
      "  cere_cd_PCR = '" & CboCrDestino.BoundText & "'"
    SubQOpenRecordset XLO_ITEM, XLT_SQL, Dinamico
    If Not XLO_ITEM.EOF Then
      MsgBox "Já existe revisão 0 do orçamento cadastrado para este Mes/Ano e Centro de Custo", _
        vbInformation + vbOKOnly, "ATENÇÃO"
      CboCrDestino.SetFocus
      funChecarOrcamento = False
      Exit Function
    End If
    funChecarOrcamento = True
  End If
  funChecarOrcamento = True
End Function

Private Sub CmdItens_Click()
  If Not funChecarCampos Then Exit Sub
  If XInserir = "C" Then
    With XGO_ORCAMENTO
        .Ano = XGO_ORCAMENTO.Ano
        .Mes = XGO_ORCAMENTO.Mes
        .PCR = XGO_ORCAMENTO.PCR
        .Revisao = LblRevisao
    End With
  Else
    With XGO_ORCAMENTO
        .Ano = Format(DtpDTMovimento.Value, "yyyy")
        .Mes = Format(DtpDTMovimento.Value, "MM")
        .PCR = CboCrDestino.BoundText
        .Revisao = LblRevisao
    End With
  End If
  subPreencheOrcamento
  subCarregarGrid
  PanPedido.Enabled = False
  CmdItens.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
  On Error Resume Next
  Conexao.Execute "DROP TABLE #Orcamento"
End Sub

Private Sub GrdItens_AfterColUpdate(ByVal ColIndex As Integer)
  Dim XLV_BOOKMARK As Variant
  On Error Resume Next
  XLV_BOOKMARK = datContas.Recordset.bookmark
  datContas.Recordset.Update
  subCarregarGrid
  datContas.Recordset.bookmark = XLV_BOOKMARK
  GrdItens.Refresh
End Sub

Private Sub GrdItens_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  If ColIndex = 2 Then
    If Not IsNumeric(GrdItens.Columns(ColIndex)) Then
        MsgBox "O conteúdo de " & GrdItens.Columns(ColIndex).Caption & _
            " deve ser numérico", vbCritical, "ATENÇÃO"
        Cancel = True
    ElseIf (CDbl(GrdItens.Columns(ColIndex).Value) > 0) And (datContas.Recordset("natureza").Value = 4) Then
        GrdItens.Columns(ColIndex).Value = GrdItens.Columns(ColIndex).Value * (-1)
    End If
  End If
End Sub


Private Sub GrdItens_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  On Error Resume Next
  If (GrdItens.Columns("Tipo") = "S") Or ((Not IsNull(datContas.Recordset("formula").Value)) And datContas.Recordset("formula").Value <> "") Then
    GrdItens.Splits(0).Columns("Valor Orçado").Locked = True
  Else
    GrdItens.Splits(0).Columns("Valor Orçado").Locked = False
  End If
  
  'Conta de Investimento ou Base Caixa
  If Trim(GrdItens.Columns("Classificacao")) = "I" Or GrdItens.Columns("BaseCaixa") = "S" Then
    CmdInvestimento.Enabled = True
  Else
    CmdInvestimento.Enabled = False
  End If
End Sub

Private Sub CmdGravar_Click()
  Dim XLO_ITEM      As ADODB.Recordset
  Dim XLO_ORCAMENTO As ADODB.Recordset

  If Not funChecarCampos Then Exit Sub
  Screen.MousePointer = vbHourglass
  On Error GoTo TrataErro
  
  Conexao.BeginTrans
  SubQOpenRecordset XLO_ITEM, "SELECT * FROM #Orcamento WHERE tipo = 'A'", Estatico
  While Not XLO_ITEM.EOF
    SubQOpenRecordset _
      XLO_ORCAMENTO, _
      "SELECT * FROM Orcamento " & _
      "WHERE orca_nr_Ano = " & Format(DtpDTMovimento.Value, "yyyy") & _
      "  AND orca_nr_mes = " & Format(DtpDTMovimento.Value, "MM") & _
      "  AND orca_nr_Revisao = " & LblRevisao.Caption & _
      "  AND cere_cd_PCR = '" & CboCrDestino.BoundText & "'" & _
      "  AND plco_cd_conta = '" & XLO_ITEM("Conta").Value & "'", _
      Estatico
    If XLO_ORCAMENTO.EOF Then
        
        'Se valor manual for nulo não gravar no banco
        If IsNull(XLO_ITEM("ValorManual").Value) Then
          'Inserção de orçamento para a conta atual
          Conexao.Execute _
            "INSERT INTO Orcamento(" & _
            "  orca_nr_Ano," & _
            "  orca_nr_Mes," & _
            "  orca_nr_Revisao," & _
            "  cere_cd_PCR," & _
            "  plco_cd_conta," & _
            "  orca_vl_valor," & _
            "  orca_dt_revisao," & _
            "  orca_tx_UltRevisao," & _
            "  orca_vl_TxDepreciacao," & _
            "  orca_vl_VlDepreciacao, orca_tx_MemoriaCalculo, orca_vl_administracao) " & _
            " VALUES(" & _
              Format(DtpDTMovimento.Value, "yyyy") & "," & _
              Format(DtpDTMovimento.Value, "MM") & "," & _
              LblRevisao.Caption & "," & _
              "'" & CboCrDestino.BoundText & "'," & _
              "'" & XLO_ITEM("conta").Value & "'," & _
              FunTrataFloat(XLO_ITEM("VlOrcado").Value) & "," & _
              FunNuloData(Date, NomeSgbd) & "," & _
              "'" & XFT_ULTREVISAO & "'," & _
              "" & FunTrataFloat(FunNuloVal(XLO_ITEM("TxDepreciacao").Value)) & "," & _
              "" & FunTrataFloat(FunNuloVal(XLO_ITEM("VlDepreciacao").Value)) & "," & _
              "'" & XLO_ITEM("MemoriaCalculo").Value & "', " & FunTrataFloat(Format$(txtAdministracao.Text, "##,##0.00")) & ")"
        Else

            Conexao.Execute _
            "INSERT INTO Orcamento(" & _
            "  orca_nr_Ano," & _
            "  orca_nr_Mes," & _
            "  orca_nr_Revisao," & _
            "  cere_cd_PCR," & _
            "  plco_cd_conta," & _
            "  orca_vl_valor, orca_vl_valormanual," & _
            "  orca_dt_revisao," & _
            "  orca_tx_UltRevisao," & _
            "  orca_vl_TxDepreciacao," & _
            "  orca_vl_VlDepreciacao," & _
            "  orca_tx_MemoriaCalculo, orca_vl_administracao) " & _
            "VALUES(" & _
              Format(DtpDTMovimento.Value, "yyyy") & "," & _
              Format(DtpDTMovimento.Value, "MM") & "," & _
              LblRevisao.Caption & "," & _
              "'" & CboCrDestino.BoundText & "'," & _
              "'" & XLO_ITEM("conta").Value & "'," & _
              FunTrataFloat(XLO_ITEM("VlOrcado").Value) & "," & FunTrataFloat(XLO_ITEM("ValorManual").Value) & "," & _
              FunNuloData(Date, NomeSgbd) & "," & _
              "'" & XFT_ULTREVISAO & "'," & _
              "" & FunTrataFloat(FunNuloVal(XLO_ITEM("TxDepreciacao").Value)) & "," & _
              "" & FunTrataFloat(FunNuloVal(XLO_ITEM("VlDepreciacao").Value)) & "," & _
              "'" & XLO_ITEM("MemoriaCalculo").Value & "', " & FunTrataFloat(Format$(txtAdministracao.Text, "##,##0.00")) & ")"
        End If
    
    Else
     'Se valor manual for nulo não gravar no banco
        If IsNull(XLO_ITEM("ValorManual").Value) Then
            'Atualização de Orçamento para a conta atual
            Conexao.Execute _
              "UPDATE Orcamento SET" & _
              "  orca_nr_Revisao = " & LblRevisao.Caption & "," & _
              "  orca_vl_valor = " & FunTrataFloat(XLO_ITEM("VlOrcado").Value) & "," & _
              "  orca_dt_revisao = " & FunNuloData(Date, NomeSgbd) & "," & _
              "  orca_tx_UltRevisao = " & "'" & XFT_ULTREVISAO & "', " & _
              "  orca_vl_TxDepreciacao = " & "" & FunTrataFloat(FunNuloVal(XLO_ITEM("TxDepreciacao").Value)) & ", " & _
              "  orca_vl_VlDepreciacao = " & "" & FunTrataFloat(FunNuloVal(XLO_ITEM("VlDepreciacao").Value)) & ", " & _
              "  orca_tx_MemoriaCalculo = " & "'" & XLO_ITEM("MemoriaCalculo").Value & "', " & _
              "  orca_vl_administracao = " & FunTrataFloat(Format$(txtAdministracao.Text, "##,##0.00")) & " " & _
              "WHERE orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
              "  AND orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
              "  AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'" & _
              "  AND plco_cd_conta = '" & XLO_ITEM("conta").Value & "'" & _
              "  AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao
        
        Else
            'Atualização de Orçamento para a conta atual
            Conexao.Execute _
              "UPDATE Orcamento SET" & _
              "  orca_nr_Revisao = " & LblRevisao.Caption & "," & _
              "  orca_vl_valor = " & FunTrataFloat(XLO_ITEM("VlOrcado").Value) & "," & _
              "  orca_vl_valormanual = " & FunTrataFloat(XLO_ITEM("valormanual").Value) & "," & _
              "  orca_dt_revisao = " & FunNuloData(Date, NomeSgbd) & "," & _
              "  orca_tx_UltRevisao = " & "'" & XFT_ULTREVISAO & "', " & _
              "  orca_vl_TxDepreciacao = " & "" & FunTrataFloat(FunNuloVal(XLO_ITEM("TxDepreciacao").Value)) & ", " & _
              "  orca_vl_VlDepreciacao = " & "" & FunTrataFloat(FunNuloVal(XLO_ITEM("VlDepreciacao").Value)) & ", " & _
              "  orca_tx_MemoriaCalculo = " & "'" & XLO_ITEM("MemoriaCalculo").Value & "'" & _
              "  orca_vl_administracao = " & FunTrataFloat(Format$(txtAdministracao.Text, "##,##0.00")) & " " & _
              "WHERE orca_nr_Ano = " & XGO_ORCAMENTO.Ano & _
              "  AND orca_nr_Mes = " & XGO_ORCAMENTO.Mes & _
              "  AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'" & _
              "  AND plco_cd_conta = '" & XLO_ITEM("conta").Value & "'" & _
              "  AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao
        End If
    End If
    XLO_ORCAMENTO.Close
    
    'Gravar informações sobre forma de pagto
    If XInserir = "A" Then
        Conexao.Execute "DELETE FROM FormaPagtoInvestimento " & _
                        " WHERE  orca_nr_Ano = " & XGO_ORCAMENTO.Ano & "" & _
                        " AND orca_nr_Mes = " & XGO_ORCAMENTO.Mes & "" & _
                        " AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'" & _
                        " AND plco_cd_conta = '" & XLO_ITEM("conta").Value & "'" & _
                        " AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & ""
    End If
  
    'Gravar informações sobre os itens de Investimento
    If XInserir = "A" Then
        Conexao.Execute "DELETE FROM FormaPagtoItens " & _
                        " WHERE itin_cd_Codigo in " & _
                        " (SELECT itin_cd_Codigo FROM ItensInvestimento " & _
                        " WHERE  orca_nr_Ano = " & XGO_ORCAMENTO.Ano & "" & _
                        " AND orca_nr_Mes = " & XGO_ORCAMENTO.Mes & "" & _
                        " AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'" & _
                        " AND plco_cd_conta = '" & XLO_ITEM("conta").Value & "'" & _
                        " AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & ")"
    End If
  
    'Gravar informações sobre os itens de Investimento
    If XInserir = "A" Then
        Conexao.Execute "DELETE FROM ItensInvestimento " & _
                        " WHERE  orca_nr_Ano = " & XGO_ORCAMENTO.Ano & "" & _
                        " AND orca_nr_Mes = " & XGO_ORCAMENTO.Mes & "" & _
                        " AND cere_cd_PCR = '" & XGO_ORCAMENTO.PCR & "'" & _
                        " AND plco_cd_conta = '" & XLO_ITEM("conta").Value & "'" & _
                        " AND orca_nr_Revisao = " & XGO_ORCAMENTO.Revisao & ""
    End If
  
    If Trim(XLO_ITEM("Classificacao").Value) = "I" Then
        'VETOR DE ITENS DE INVESTIMENTO
        If VetorItem(0, 0) <> Empty Then
            subGravaItensInventario XLO_ITEM
        End If
    ElseIf XLO_ITEM("BaseCaixa").Value = "S" Then
        'VETOR DE FORMA DE PAGAMENTO
        If Vetor(0, 0) <> Empty Then
            subGravaFormaPagto XLO_ITEM
        End If
    End If
    XLO_ITEM.MoveNext
  Wend
  
  'Atualiza a revisão do orçamento anterior
  If XInserir = "I" Or XInserir = "R" Or XInserir = "C" Then
    Conexao.Execute _
      "UPDATE Orcamento SET orca_tx_UltRevisao = 'N' " & _
      "WHERE orca_nr_Ano = " & Format(DtpDTMovimento.Value, "yyyy") & _
      "  AND orca_nr_mes = " & Format(DtpDTMovimento.Value, "MM") & _
      "  AND orca_nr_Revisao <> " & LblRevisao.Caption & _
      "  AND cere_cd_PCR = '" & CboCrDestino.BoundText & "'"
  End If
  
  Conexao.CommitTrans
  
  Screen.MousePointer = vbDefault
  XGB_RESPOSTA = True
  Unload Formulario
  Exit Sub

TrataErro:
  Conexao.RollbackTrans
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "Erro"
  Screen.MousePointer = vbDefault
End Sub

Private Sub CmdImprimir_Click()
  Call subImprimeListagemGRIDUnBound(1, GrdItens.PrintInfo, "Orçamento de " & CStr(DtpDTMovimento.Value) & " do C.C. " & CboCrDestino.Text)
End Sub

Private Sub CmdSair_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub Form_Resize()
  On Error Resume Next
  GrdItens.Height = Me.ScaleHeight - (PanBotoes.Height + PanPedido.Height)
End Sub

Private Sub subGravaItensInventario(XLO_ITEM As ADODB.Recordset)
    Dim XLO_REGISTRO As ADODB.Recordset
    Dim XLL_CODITEM As Long
    Dim x As Integer
    Dim y As Integer
    
    For x = 0 To VetorItem.UpperBound(1)
        If VetorItem(x, 0) = CStr(XLO_ITEM("conta").Value) Then
            'Abre o banco de Dados
            SubQOpenRecordset XLO_REGISTRO, "SELECT * FROM ItensInvestimento WHERE itin_cd_Codigo= -1", Dinamico
            XLO_REGISTRO.AddNew
                
            XLO_REGISTRO!plco_cd_conta = XLO_ITEM("conta").Value
            XLO_REGISTRO!orca_nr_Ano = XGO_ORCAMENTO.Ano
            XLO_REGISTRO!orca_nr_Revisao = XGO_ORCAMENTO.Revisao
            XLO_REGISTRO!cere_cd_Pcr = XGO_ORCAMENTO.PCR
            XLO_REGISTRO!orca_nr_Mes = XGO_ORCAMENTO.Mes
            XLO_REGISTRO!itin_dt_Aquisicao = VetorItem(x, 1)
            XLO_REGISTRO!itin_tx_Descricao = VetorItem(x, 2)
            XLO_REGISTRO!itin_nr_Qtd = VetorItem(x, 3)
            XLO_REGISTRO!itin_vl_VlUnitario = VetorItem(x, 4)
            XLO_REGISTRO!itin_vl_valor = VetorItem(x, 5)
                    
            XLO_REGISTRO.Update
            XLL_CODITEM = XLO_REGISTRO!itin_cd_Codigo
            XLO_REGISTRO.Close
                        
            'INSERE A FORMA DE PAGAMENTO DESTE ITEM
            If VetorFPItem(0, 0) <> Empty Then
                For y = 0 To VetorFPItem.UpperBound(1)
                    If VetorItem(x, 6) = VetorFPItem(y, 4) Then
                        Conexao.Execute "INSERT INTO FormaPagtoItens " & _
                                    "(itin_cd_Codigo, fpit_dt_Pagamento, fpit_vl_Valor) " & _
                                    " VALUES (" & XLL_CODITEM & ", " & FunNuloData(VetorFPItem(y, 1), NomeSgbd) & ", " & FunTrataFloat(VetorFPItem(y, 2)) & " )"
                    End If
                Next
            End If
        End If
    Next
        
End Sub

Private Sub subGravaFormaPagto(XLO_ITEM As ADODB.Recordset)
    Dim x As Integer
    
    For x = 0 To Vetor.UpperBound(1)
        If Vetor(x, 0) = CStr(XLO_ITEM("conta").Value) Then
            Conexao.Execute "INSERT INTO FormaPagtoInvestimento " & _
                    "(fpin_dt_Pagamento, fpin_vl_Valor, plco_cd_conta, orca_nr_ano, orca_nr_mes, cere_cd_pcr, orca_nr_revisao) " & _
                    " VALUES (" & FunNuloData(Vetor(x, 1), NomeSgbd) & ", " & FunTrataFloat(Vetor(x, 2)) & ", " & _
                    " '" & CStr(XLO_ITEM("conta").Value) & "', " & XGO_ORCAMENTO.Ano & ", " & XGO_ORCAMENTO.Mes & ", " & _
                    " '" & XGO_ORCAMENTO.PCR & "', " & XGO_ORCAMENTO.Revisao & ")"
        End If
    Next
        
End Sub


Private Sub subCarregarGrid()
    
    Dim XLO_RSORC As ADODB.Recordset
    Dim VLT_CAMPOS() As String, VLF_VALORES() As Double
   'Dim memoria As String
  
   'Abre o recordset pegando os registros que contém fórmulas
   SubQOpenRecordset XLO_RSORC, "SELECT * FROM #Orcamento WHERE Tipo = 'A' AND (Formula IS NOT NULL AND Formula <> '' OR MemoriaCalculo IS NOT NULL AND MemoriaCalculo <> '' AND ValorManual is null)", Estatico
   
   While Not XLO_RSORC.EOF
        
        'Calcula o valor das contas que possuem memória de cálculo
        If XLO_RSORC("memoriacalculo").Value <> "" Then
              
            VLT_CAMPOS = funDecodificaCampos(XLO_RSORC("memoriacalculo").Value)

            VLF_VALORES = funPegaValores(VLT_CAMPOS)
            
            Conexao.Execute _
            "UPDATE #Orcamento SET" & _
            "  VlOrcado = " & FunTrataFloat(funCalculaFormula(XLO_RSORC("memoriacalculo").Value, VLF_VALORES)) & " " & _
            "WHERE Conta = " & XLO_RSORC("Conta").Value
            
        'Calcula o valor das contas que possuem formulas
        ElseIf (XLO_RSORC("formula").Value <> "") And IsNull(XLO_RSORC("valormanual").Value) Then
            
            VLT_CAMPOS = funDecodificaCampos(XLO_RSORC("formula").Value)
            
            VLF_VALORES = funPegaValores(VLT_CAMPOS)
            
            Conexao.Execute _
            "UPDATE #Orcamento SET" & _
            "  VlOrcado = " & FunTrataFloat(funCalculaFormula(XLO_RSORC("formula").Value, VLF_VALORES)) & " " & _
            "WHERE Conta = " & XLO_RSORC("Conta").Value
        
        End If
        
        
        XLO_RSORC.MoveNext
   Wend
   XLO_RSORC.Close
  
   'Calcula novamente somente os valores que possuem memória de cálculo. Podem existir fórmulas que dependam do cálculo acima
   SubQOpenRecordset XLO_RSORC, "SELECT * FROM #Orcamento WHERE Tipo = 'A' AND (Formula IS NOT NULL AND Formula <> '' OR MemoriaCalculo IS NOT NULL AND MemoriaCalculo <> '')  AND ValorManual = 0 ", Estatico
   While Not XLO_RSORC.EOF
  
        If XLO_RSORC("memoriacalculo").Value <> "" Then
        
             VLT_CAMPOS = funDecodificaCampos(XLO_RSORC("memoriacalculo").Value)
             VLF_VALORES = funPegaValores(VLT_CAMPOS)
             Conexao.Execute _
             "UPDATE #Orcamento SET" & _
             " VlOrcado = " & FunTrataFloat(funCalculaFormula(XLO_RSORC("memoriacalculo").Value, VLF_VALORES)) & " " & _
             " WHERE Conta = " & XLO_RSORC("Conta").Value
        
        End If
        
        XLO_RSORC.MoveNext
   Wend
   XLO_RSORC.Close
   
  'Total da tela
   SubQOpenRecordset XLO_RSORC, "SELECT sum(VlOrcado) AS TOTAL FROM #Orcamento WHERE Tipo = 'A'", Estatico
   While Not XLO_RSORC.EOF
       LblValorTotal.Caption = Format(XLO_RSORC!Total, "standard")
       XLO_RSORC.MoveNext
   Wend
   XLO_RSORC.Close

   'Calcula os valores sintéticos das contas
   subCalculaValoresSinteticos
   'Carrega o Grid
   subConectarControleDadosNV datContas, "SELECT * FROM #Orcamento ORDER BY CodEstruturado", Estatico
End Sub

Private Sub TxtVlUnit_LostFocus()
    If IsNumeric(TxtQtdItem.Text) And IsNumeric(TxtVlUnit.Text) Then
        TxtValorItem.Text = Format((CDbl(TxtQtdItem.Text) * CDbl(TxtVlUnit.Text)), "standard")
        TxtVlUnit.Text = Format(CDbl(TxtVlUnit.Text), "standard")
    End If
End Sub
