VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDevFornecedor 
   Caption         =   "Devolução para Fornecedor"
   ClientHeight    =   5385
   ClientLeft      =   300
   ClientTop       =   1905
   ClientWidth     =   9345
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   9345
   Begin Threed.SSPanel PanAltUnidade 
      Height          =   2400
      Left            =   765
      TabIndex        =   4
      Top             =   2955
      Visible         =   0   'False
      Width           =   3750
      _Version        =   65536
      _ExtentX        =   6615
      _ExtentY        =   4233
      _StockProps     =   15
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
      BorderWidth     =   2
      BevelInner      =   1
      Begin VB.CommandButton CmdConfirmarItem 
         BackColor       =   &H00000000&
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
         Left            =   1080
         TabIndex        =   13
         Top             =   1950
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairItem 
         BackColor       =   &H00000000&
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
         Left            =   2370
         TabIndex        =   12
         Top             =   1950
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   315
         Left            =   1920
         TabIndex        =   11
         Text            =   "TxtVlQuantidade"
         Top             =   1140
         Width           =   1575
      End
      Begin VB.TextBox TxtVlCustomedio 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   315
         Left            =   1920
         TabIndex        =   10
         Text            =   "TxtVlCustomedio"
         Top             =   1500
         Width           =   1575
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmDevFornecedor.frx":0000
         Height          =   330
         Left            =   1920
         TabIndex        =   9
         Top             =   750
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "unfo_cd_UnidadeFornecimento"
         BoundColumn     =   "unfo_cd_UnidadeFornecimento"
         Text            =   "CboUnidadeFoenecimento"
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
      Begin MSAdodcLib.Adodc DatUnidadeFornecimento 
         Height          =   330
         Left            =   120
         Top             =   2025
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
         Caption         =   "DatUnidadeFornecimento"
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
      Begin VB.Label LblValor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "ValorUnitário:"
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   75
         TabIndex        =   8
         Top             =   1530
         Width           =   1755
      End
      Begin VB.Label LblQuantidade 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Quantidade a devolver:"
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   75
         TabIndex        =   7
         Top             =   1185
         Width           =   1755
      End
      Begin VB.Label LblUnidade 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade:"
         ForeColor       =   &H00800000&
         Height          =   345
         Left            =   75
         TabIndex        =   6
         Top             =   840
         Width           =   1755
      End
      Begin VB.Label LblMaterial 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Material"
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
         Height          =   540
         Left            =   165
         TabIndex        =   5
         Top             =   105
         Width           =   3405
      End
   End
   Begin VB.CommandButton CmdAltUnidade 
      Caption         =   "&Alterar Unidade"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3390
      TabIndex        =   3
      Top             =   5040
      Width           =   2055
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
      Height          =   300
      Left            =   6210
      TabIndex        =   2
      Top             =   5040
      Width           =   1470
   End
   Begin TrueDBGrid70.TDBGrid GrdItens 
      Height          =   2730
      Left            =   75
      TabIndex        =   1
      Top             =   2220
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   4815
      _LayoutType     =   4
      _RowHeight      =   32
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Material"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "00000-0"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Material"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Natureza"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Un."
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Quantidade Recebida"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Quantidade já devolvida"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Quantidade a devolver"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "mate_cd_reduzido"
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor Unitário"
      Columns(8).DataField=   ""
      Columns(8).NumberFormat=   "0.0000"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "QtdOriginal"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Valor IPI"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "ValUnitDistribuido"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   12
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=12"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1508"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1429"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74257"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=4842"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=4763"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=74256"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=1773"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=1693"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=74256"
      Splits(0)._ColumnProps(24)=   "Column(2).Visible=0"
      Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(28)=   "Column(3).Width=953"
      Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=873"
      Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=74257"
      Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(34)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=1984"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1905"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=74258"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=2117"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2037"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=74258"
      Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=1879"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=1799"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=66066"
      Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(59)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=66064"
      Splits(0)._ColumnProps(64)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(67)=   "Column(8).Width=1905"
      Splits(0)._ColumnProps(68)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._WidthInPix=1826"
      Splits(0)._ColumnProps(70)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=74258"
      Splits(0)._ColumnProps(72)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(73)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(74)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(75)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(76)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(77)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(78)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(79)=   "Column(9)._ColStyle=74256"
      Splits(0)._ColumnProps(80)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(81)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(82)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(83)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(84)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(85)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(87)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(88)=   "Column(10)._ColStyle=74256"
      Splits(0)._ColumnProps(89)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(90)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(91)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(92)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(93)=   "Column(10)._MinWidth=82079520"
      Splits(0)._ColumnProps(94)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(95)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(96)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(97)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(98)=   "Column(11)._ColStyle=74256"
      Splits(0)._ColumnProps(99)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(100)=   "Column(11).AllowFocus=0"
      Splits(0)._ColumnProps(101)=   "Column(11).Order=12"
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
      HeadLines       =   2,5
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.alignment=2"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=-1,.fontsize=825"
      _StyleDefs(9)   =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(20)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(33)  =   ":id=70,.wraptext=-1,.locked=-1"
      _StyleDefs(34)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(35)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=45"
      _StyleDefs(36)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=47"
      _StyleDefs(37)  =   "Splits(0).Columns(1).Style:id=66,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(38)  =   ":id=66,.wraptext=-1,.locked=-1"
      _StyleDefs(39)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=44,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=45"
      _StyleDefs(41)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=47"
      _StyleDefs(42)  =   "Splits(0).Columns(2).Style:id=32,.parent=43,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=44"
      _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=45"
      _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=47"
      _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=28,.parent=43,.alignment=2,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=44"
      _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=45"
      _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=47"
      _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=62,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=44"
      _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=45"
      _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=47"
      _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=24,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=44"
      _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=45"
      _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=47"
      _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=20,.parent=43,.alignment=1"
      _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
      _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
      _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
      _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=16,.parent=43"
      _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=13,.parent=44"
      _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=14,.parent=45"
      _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=15,.parent=47"
      _StyleDefs(66)  =   "Splits(0).Columns(8).Style:id=78,.parent=43,.alignment=1,.locked=-1"
      _StyleDefs(67)  =   "Splits(0).Columns(8).HeadingStyle:id=75,.parent=44"
      _StyleDefs(68)  =   "Splits(0).Columns(8).FooterStyle:id=76,.parent=45"
      _StyleDefs(69)  =   "Splits(0).Columns(8).EditorStyle:id=77,.parent=47"
      _StyleDefs(70)  =   "Splits(0).Columns(9).Style:id=74,.parent=43,.locked=-1"
      _StyleDefs(71)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=44"
      _StyleDefs(72)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=45"
      _StyleDefs(73)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=47"
      _StyleDefs(74)  =   "Splits(0).Columns(10).Style:id=58,.parent=43,.locked=-1"
      _StyleDefs(75)  =   "Splits(0).Columns(10).HeadingStyle:id=55,.parent=44"
      _StyleDefs(76)  =   "Splits(0).Columns(10).FooterStyle:id=56,.parent=45"
      _StyleDefs(77)  =   "Splits(0).Columns(10).EditorStyle:id=57,.parent=47"
      _StyleDefs(78)  =   "Splits(0).Columns(11).Style:id=82,.parent=43,.locked=-1"
      _StyleDefs(79)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=44"
      _StyleDefs(80)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=45"
      _StyleDefs(81)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=47"
      _StyleDefs(82)  =   "Named:id=33:Normal"
      _StyleDefs(83)  =   ":id=33,.parent=0"
      _StyleDefs(84)  =   "Named:id=34:Heading"
      _StyleDefs(85)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(86)  =   ":id=34,.wraptext=-1"
      _StyleDefs(87)  =   "Named:id=35:Footing"
      _StyleDefs(88)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(89)  =   "Named:id=36:Selected"
      _StyleDefs(90)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(91)  =   "Named:id=37:Caption"
      _StyleDefs(92)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(93)  =   "Named:id=38:HighlightRow"
      _StyleDefs(94)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(95)  =   "Named:id=39:EvenRow"
      _StyleDefs(96)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(97)  =   "Named:id=40:OddRow"
      _StyleDefs(98)  =   ":id=40,.parent=33"
      _StyleDefs(99)  =   "Named:id=41:RecordSelector"
      _StyleDefs(100) =   ":id=41,.parent=34"
      _StyleDefs(101) =   "Named:id=42:FilterBar"
      _StyleDefs(102) =   ":id=42,.parent=33"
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
      Height          =   300
      Left            =   7845
      TabIndex        =   0
      Top             =   5040
      Width           =   1470
   End
   Begin Threed.SSFrame fraDevolucao 
      Height          =   2190
      Left            =   60
      TabIndex        =   14
      Top             =   0
      Width           =   9255
      _Version        =   65536
      _ExtentX        =   16325
      _ExtentY        =   3863
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtNRequisicao 
         Height          =   315
         Left            =   1230
         MaxLength       =   10
         TabIndex        =   15
         Text            =   "TxtNRequisicao"
         Top             =   1260
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   4365
         TabIndex        =   16
         Top             =   1260
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65929217
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmDevFornecedor.frx":0025
         Height          =   315
         Left            =   1230
         TabIndex        =   17
         Top             =   195
         Width           =   4470
         _ExtentX        =   7885
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_Fantasia"
         BoundColumn     =   "focl_cd_FornCli"
         Text            =   "CboFornecedor"
      End
      Begin Threed.SSCommand CmdLimpaFornecedor 
         Height          =   315
         Left            =   5760
         TabIndex        =   18
         Top             =   210
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmDevFornecedor.frx":0041
         Picture         =   "FrmDevFornecedor.frx":0493
      End
      Begin MSDataListLib.DataCombo CboNotas 
         Bindings        =   "FrmDevFornecedor.frx":05A5
         Height          =   315
         Left            =   1230
         TabIndex        =   19
         Top             =   675
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "NotaFiscal"
         BoundColumn     =   "enma_nr_Ordem"
         Text            =   "enma_nr_NotaFiscal"
      End
      Begin Threed.SSCommand CmdLimpaNotas 
         Height          =   315
         Left            =   3810
         TabIndex        =   20
         Top             =   690
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmDevFornecedor.frx":05BC
         Picture         =   "FrmDevFornecedor.frx":0A0E
      End
      Begin VB.Label LblDtConsumo 
         Caption         =   "LblDtConsumo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   315
         Left            =   4410
         TabIndex        =   44
         Top             =   735
         Width           =   1335
      End
      Begin VB.Label LblValTotNFD 
         Caption         =   "LblValTotNFD"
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
         Height          =   240
         Left            =   3120
         TabIndex        =   43
         Top             =   1815
         Width           =   1665
      End
      Begin VB.Label LblTotNFD 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Valor Total da NF de Devolução:"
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
         TabIndex        =   42
         Top             =   1800
         Width           =   2835
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00800000&
         BorderWidth     =   2
         X1              =   7860
         X2              =   9105
         Y1              =   645
         Y2              =   645
      End
      Begin VB.Label LblSubTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblSubTotal"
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
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   41
         Top             =   675
         Width           =   1200
      End
      Begin VB.Label LblSubTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Sub-Total:"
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
         Index           =   0
         Left            =   6930
         TabIndex        =   40
         Top             =   675
         Width           =   900
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00000080&
         BorderWidth     =   2
         X1              =   7830
         X2              =   9120
         Y1              =   1830
         Y2              =   1830
      End
      Begin VB.Label LblNF 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Nota Fiscal:"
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
         Left            =   135
         TabIndex        =   39
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label LblFornecedor 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Fornecedor:"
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
         Left            =   135
         TabIndex        =   38
         Top             =   255
         Width           =   1035
      End
      Begin VB.Label LblRequisicao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Nº da NF Devolução:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   150
         TabIndex        =   37
         Top             =   1110
         Width           =   1035
         WordWrap        =   -1  'True
      End
      Begin VB.Label LblDtSaida 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Data da Devolução:"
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
         Left            =   2595
         TabIndex        =   36
         Top             =   1320
         Width           =   1725
      End
      Begin VB.Label LblVlTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Valor Total:"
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
         Left            =   6825
         TabIndex        =   35
         Top             =   1890
         Width           =   1005
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "LblValorTotal"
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
         Height          =   255
         Left            =   7920
         TabIndex        =   34
         Top             =   1890
         Width           =   1200
      End
      Begin VB.Label LblFrete 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Frete:"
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
         Index           =   0
         Left            =   7320
         TabIndex        =   33
         Top             =   1140
         Width           =   510
      End
      Begin VB.Label LblDescontos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Descontos:"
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
         Index           =   0
         Left            =   6855
         TabIndex        =   32
         Top             =   930
         Width           =   975
      End
      Begin VB.Label LblVlMercadoria 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Vl. Mercadoria:"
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
         Index           =   0
         Left            =   6525
         TabIndex        =   31
         Top             =   180
         Width           =   1305
      End
      Begin VB.Label LblSeguro 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Seguro:"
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
         Index           =   0
         Left            =   7155
         TabIndex        =   30
         Top             =   1350
         Width           =   675
      End
      Begin VB.Label LblOutrasDespesas 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Outras Despesas:"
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
         Index           =   0
         Left            =   6315
         TabIndex        =   29
         Top             =   1560
         Width           =   1515
      End
      Begin VB.Label LblVlMercadoria 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblVlMercadoria"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   28
         Top             =   180
         Width           =   1200
      End
      Begin VB.Label LblFrete 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblFrete"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   27
         Top             =   1155
         Width           =   1200
      End
      Begin VB.Label LblSeguro 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblSeguro"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   26
         Top             =   1380
         Width           =   1200
      End
      Begin VB.Label LblIpi 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "Total de Ipi:"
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
         Index           =   0
         Left            =   6780
         TabIndex        =   25
         Top             =   405
         Width           =   1050
      End
      Begin VB.Label LblOutrasDespesas 
         Alignment       =   1  'Right Justify
         Caption         =   "LblOutrasDespesas"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   24
         Top             =   1605
         Width           =   1200
      End
      Begin VB.Label LblDescontos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblDescontos"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   23
         Top             =   930
         Width           =   1200
      End
      Begin VB.Label LblIpi 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "LblIpi"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   22
         Top             =   405
         Width           =   1200
      End
      Begin VB.Label LblNFFinan 
         Caption         =   "LblNFFinan"
         Height          =   255
         Left            =   4890
         TabIndex        =   21
         Top             =   1860
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   135
      Top             =   5535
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
      Caption         =   "DatFornecedor"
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
   Begin MSAdodcLib.Adodc DatNotas 
      Height          =   330
      Left            =   3135
      Top             =   5535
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
      Caption         =   "DatNotas"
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
End
Attribute VB_Name = "FrmDevFornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO

Dim VFV_ITENS As New XArray       'Vetor do grid de Itens que deverão ser definidos os vencedores
Dim XFT_CCOrigem         As String       'CC Origem da Devolução
Dim XFD_ULTENTRADA       As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFT_UNIITEM          As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFF_FATOR            As Double       'Fator de conversão da unidade
Dim XFT_UNPADRAO         As String       'unidade padrão para gravação
Dim XLD_DTCONSUMO        As Date         'Data da requisição de consumo
Dim XLD_NATUREZADOCUMENTO  As Date       'Natureza do documento que será devolvido
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro

' Prepara para inclusão
Private Sub subPrepararInsercao()
    CboFornecedor.BoundText = ""
    CboNotas.Enabled = False
    CmdLimpaNotas.Enabled = False
    TxtNRequisicao.Text = ""
    DtpDTMovimento.Value = Date

    LblVlMercadoria(1).Caption = FunFormtCasaDesc(0, 2)
    LblFrete(1).Caption = FunFormtCasaDesc(0, 2)
    LblSeguro(1).Caption = FunFormtCasaDesc(0, 2)
    LblOutrasDespesas(1).Caption = FunFormtCasaDesc(0, 2)
    LblDescontos(1).Caption = FunFormtCasaDesc(0, 2)
    LblIpi(1).Caption = FunFormtCasaDesc(0, 2)
    DtpDTMovimento.Value = Date
    LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
    LblSubTotal(1).Caption = FunFormtCasaDesc(0, 2)
    LblValTotNFD.Caption = FunFormtCasaDesc(0, 2)
    LblDtConsumo.Caption = ""
    LblNFFinan.Caption = ""

    VFV_ITENS.ReDim 0, 0, 0, GrdItens.Columns.Count - 1
    VFV_ITENS.Clear
    Set GrdItens.Array = VFV_ITENS
    GrdItens.ReBind
    GrdItens.Enabled = False
'    CmdAlterar.Enabled = False
'    CmdExcluir.Enabled = False
    CmdGravar.Enabled = True
    Screen.MousePointer = vbDefault
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
'variaveis
    Dim XLO_SALDO As adodb.Recordset
    Dim XLF_SALDO As Double
    Dim XLF_SALDOATUAL As Double
    Dim XLF_SALDODIA As Double
    Dim XLI_TIPOSALDO As Integer
    
    funChecarCampos = True
    If DtpDTMovimento.Value > Date Then
        MsgBox "A Data de Devolução Não pode ser Superior a data Corrente", _
        vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    'A data da devoluçao de consumo não pode ser inferior a data do consumo
    If CVDate(DtpDTMovimento.Value) < XLD_DTCONSUMO Then
        MsgBox "A data da devoluçao não pode ser inferior a data da entrada da NF (" & Format(XLD_DTCONSUMO, "dd/mm/yyyy") & ")", _
        vbInformation + vbOKOnly, "ATENÇÃO"
        DtpDTMovimento.SetFocus
        Exit Function
    End If
    
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function

    'verifica se foi informado o n da requisicao
    If FunObrigatorioTXT(TxtNRequisicao, "É Obrigatório informa o N.º da Nota Fiscal de Devolução") Then Exit Function
    
'CHECA SALDO DO MATERIAL
    Call DtpDTMovimento_Change
    If Not XFB_CHECASALDO Then
        Exit Function
    End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona("C") Then
            Exit Function
        End If
    End If
    
    funChecarCampos = False
End Function


Private Sub subContabilidade()
    Dim XLD_VENCIMENTO As Date
    Dim XLB_PROVISIONA As Boolean
    Dim VLX_CONTCAT         As New XArrayDB
    Dim XLT_CONTAESTOQUE    As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLT_CONTAFORNECEDOR As String
    Dim XLB_TESTA           As Boolean
    Dim XLI_CATEGORIA       As Integer
    Dim XLI_X               As Integer
    Dim XLT_DESCFORNECEDOR  As String
    Dim XLT_HISTORICO       As String
    Dim XLI_LOTE            As Integer
    Dim XLI_LANCAMENTO      As Integer
    Dim XLD_COMPETENCIA     As Date
    Dim XLO_CHECK           As adodb.Recordset
    Dim XLT_SQL             As String
    Dim XLF_VLNOTA          As Double
    Dim XLF_VLNOTAIPI       As Double
    Dim XLF_VLITEM          As Double
    Dim XLF_PCITEM          As Double
    Dim XLT_PCR             As String
    Dim XLO_CATEGORIA       As adodb.Recordset
    
    'Só contabiliza se o tipo de contabilização for Base Provisão
    If XGT_TIPOEXPORTACAO <> "PC" Then
        Exit Sub
    End If
    
    XLB_PROVISIONA = funProvisiona("G")   'Gravar
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        'DISTRIBUIÇÃO
        'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
        VLX_CONTCAT.ReDim 0, 0, 0, 1
        'SELECIONA O VALOR DO ITEM NA NOTA
        For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
            XLF_VLITEM = (VFV_ITENS(XGI_INDICE, 6) * VFV_ITENS(XGI_INDICE, 11))
            
            XLT_CONTAESTOQUE = ""
            XLT_CONTAAPLICACAO = ""
            XGT_SQL = "SELECT * FROM Materiais WHERE mate_cd_reduzido = " & VFV_ITENS(XGI_INDICE, 7)
            SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
            XLL_CATEGORIA = XLO_CATEGORIA!cate_cd_categoria
            XLO_CATEGORIA.Close
            XLB_TESTA = funChecaCategoria(CStr(XLL_CATEGORIA), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
            If VLX_CONTCAT(0, 0) = Empty Then
                VLX_CONTCAT(0, 0) = XLT_CONTAESTOQUE
                VLX_CONTCAT(0, 1) = (XLF_VLITEM)
            Else
                XLI_CATEGORIA = -1
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    If XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 0) Then
                        XLI_CATEGORIA = XLI_X
                        Exit For
                    End If
                Next
                If XLI_CATEGORIA = -1 Then
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                    VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(XLI_CATEGORIA, 1) = 0
                End If
                VLX_CONTCAT(XLI_CATEGORIA, 1) = VLX_CONTCAT(XLI_CATEGORIA, 1) + (XLF_VLITEM)
            End If
        Next
        
        'Pegar a Conta do Fornecedor
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'EO - Estoque Devolução Fornecedor
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Chave) & " AND " & _
                          "lanc_tx_Origem = 'EO' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        XLT_HISTORICO = "Devolução Fornecedor (" & XLT_DESCFORNECEDOR & ") NF " & TxtNRequisicao.Text
        XLT_PCR = "Null"
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EO - Estoque Devolução Fornecedor
        XLD_COMPETENCIA = DtpDTMovimento.Value
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EO' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
            XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        'Gravação dos Lançamentos
        For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
            'XLI_LANCAMENTO = XLI_LANCAMENTO + 1
            XLI_LANCAMENTO = funDefinirCodigoLanc(XLD_COMPETENCIA, XLI_LOTE)
            XLT_SQL = "INSERT INTO Lancamentos (" & _
                            "lanc_dt_Data, " & _
                            "lanc_nr_Lote, " & _
                            "lanc_cd_Lanc, " & _
                            "empr_cd_empresa, " & _
                            "plco_cd_Debito," & _
                            "cere_cd_pcrDebitar, " & _
                            "plco_cd_Credito, " & _
                            "cere_cd_pcrCreditar, " & _
                            "lanc_vl_valor," & _
                            "lanc_tx_historico, " & _
                            "lanc_tx_Origem, " & _
                            "lanc_cd_Estoque " & _
                            ") "
            XLT_SQL = XLT_SQL & " VALUES (" & _
                            FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                            CStr(XLI_LOTE) & "," & _
                            CStr(XLI_LANCAMENTO) & "," & _
                            PCodEmpresa & ",'" & _
                            XLT_CONTAFORNECEDOR & "'," & _
                            XLT_PCR & ", '" & _
                            VLX_CONTCAT(XLI_X, 0) & "', " & _
                            "Null" & ", " & _
                            FunTrataFloat(VLX_CONTCAT(XLI_X, 1)) & ", '" & _
                            XLT_HISTORICO & "', '" & _
                            "EO" & "'," & _
                            CStr(Chave) & _
                            ")"
            Conexao.Execute XLT_SQL
        Next
        
    End If
    '***********************************************

End Sub

Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        If XInserir = "C" Then
            XGT_SQL = "SELECT * FROM ConsESTNotaFiscalEntrada " & _
                      "WHERE focl_cd_FornCli=" & CboFornecedor.BoundText & _
                        " AND empr_cd_empresa = " & CStr(PCodEmpresa) & _
                        " AND cere_cd_pcrentrada = '" & XFT_CODALMOXARIFADO & "'"
        Else
            XGT_SQL = "SELECT * FROM ConsESTNotaFiscalEntrada " & _
                      "WHERE focl_cd_FornCli=" & CboFornecedor.BoundText & _
                        " AND Status <> 'R' AND empr_cd_empresa = " & CStr(PCodEmpresa) & _
                        " AND cere_cd_pcrentrada = '" & XFT_CODALMOXARIFADO & "'"
        End If
        If XInserir = "I" Then
            XGT_SQL = XGT_SQL & " AND nofi_cd_NotaGlosaDev is Null"
        End If
        subConectarControleDadosNV DatNotas, XGT_SQL, Estatico
        CboNotas.BoundText = ""
        LblNF.Enabled = True
        CboNotas.Enabled = True
        CmdLimpaNotas.Enabled = True
    Else
        CboNotas.BoundText = ""
        CboNotas.Enabled = False
        CmdLimpaNotas.Enabled = False
        LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
    End If
End Sub

Private Sub CboNotas_Change()
    LblVlMercadoria(1).Caption = FunFormtCasaDesc(0, 2)
    LblFrete(1).Caption = FunFormtCasaDesc(0, 2)
    LblSeguro(1).Caption = FunFormtCasaDesc(0, 2)
    LblOutrasDespesas(1).Caption = FunFormtCasaDesc(0, 2)
    LblDescontos(1).Caption = FunFormtCasaDesc(0, 2)
    LblIpi(1).Caption = FunFormtCasaDesc(0, 2)
    LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
    LblSubTotal(1).Caption = FunFormtCasaDesc(0, 2)
    LblValTotNFD.Caption = FunFormtCasaDesc(0, 2)
    LblDtConsumo.Caption = ""
    
    If CboNotas.Text <> "" Then
        DatNotas.Recordset.Bookmark = CboNotas.SelectedItem
       
        LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
        subPreencherGRID
    Else
        TxtNRequisicao.Text = ""
        DtpDTMovimento.Value = Date
        VFV_ITENS.ReDim 0, 0, 0, GrdItens.Columns.Count - 1
        VFV_ITENS.Clear
        Set GrdItens.Array = VFV_ITENS
        GrdItens.ReBind
        GrdItens.Enabled = False
    End If
End Sub

Private Sub CboUnidadeFornecimento_Change()
    Dim XLF_QTATUAL As Double
    Dim XLF_QTNOVA  As Double
    'CONVERTE UNIDADE
    If FunNulo(CboUnidadeFornecimento.Text) <> "" Then
        If CboUnidadeFornecimento.Text <> XFT_UNIITEM Then
            XLF_QTATUAL = TxtVlQuantidade.Text
            If XLF_QTATUAL <> 0 Then
                XLF_QTNOVA = FunConverteUnContr(GrdItens.Columns("mate_cd_reduzido"), _
                            FunNuloVal(TxtVlQuantidade.Text), _
                            XFT_UNIITEM, CboUnidadeFornecimento.Text)
                TxtVlQuantidade.Text = XLF_QTNOVA
                TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
                XFF_FATOR = XLF_QTATUAL / XLF_QTNOVA
            Else
                If FunNulo(XFT_UNIITEM) = "" Then
                    XFT_UNIITEM = CboUnidadeFornecimento.Text
                End If
                XLF_QTNOVA = FunConverteUnContr(GrdItens.Columns("mate_cd_reduzido"), _
                            "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                XFF_FATOR = XLF_QTNOVA / 1
            End If
            TxtVlCustomedio.Text = TxtVlCustomedio.Text * XFF_FATOR
            TxtVlCustomedio.Text = FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub

'CONVERTE A QUANTIDADE PARA UNID. DE CONTROLE PADRAO
Function FunConvUnPdForn(XLL_MATERIAL As Long, _
                           XLT_UNFORN As String, _
                            XLF_QUANT As Double) As Double
                            
    Dim XLO_UNIDADE As Object       'QUERY DE INFORMAÇÕES DE UN DOS ITEMS

    'selecao de unidade
    SubQOpenRecordset XLO_UNIDADE, "SELECT * FROM UnidadesFornecimento " & _
                                " WHERE mate_cd_Reduzido = " & XLL_MATERIAL & _
                                " ORDER BY mate_cd_Reduzido", Estatico
    'VERIFICA SE UNIDADE PADRÃO = UNIDADE FORNECIMENTO
    XLO_UNIDADE.Filter = "unfo_bl_UnidadeFornecimento='S'"
    XFT_UNPADRAO = XLO_UNIDADE.Fields("unfo_cd_UnidadeFornecimento")
    If XFT_UNPADRAO <> XLT_UNFORN Then
        XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNFORN & "'"
        XFF_FATOR = XLO_UNIDADE.Fields("unfo_vl_UnidadeFornecimento")
        FunConvUnPdForn = XLF_QUANT * XFF_FATOR
    Else
        FunConvUnPdForn = XLF_QUANT
        XFF_FATOR = 1
    End If
    XLO_UNIDADE.Close
    Set XLO_UNIDADE = Nothing

End Function

Private Sub CmdAltUnidade_Click()
    Dim XLT_SQL As String
    
    If VFV_ITENS(0, 0) <> Empty Then
        GrdItens.Enabled = False
        PanAltUnidade.Visible = True
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdSair.Enabled = False
        CmdAltUnidade.Enabled = False
        
        XLT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & GrdItens.Columns("mate_cd_reduzido")
        subConectarControleDadosNV DatUnidadeFornecimento, XLT_SQL, Estatico
        
        TxtVlCustomedio.Text = GrdItens.Columns("Valor Unitário")
        TxtVlQuantidade.Text = GrdItens.Columns("Quantidade a devolver")
        XFT_UNIITEM = GrdItens.Columns("Un.").Value
        CboUnidadeFornecimento.BoundText = GrdItens.Columns("Un.").Value
        CboUnidadeFornecimento.SetFocus
    End If
End Sub

Private Sub CmdConfirmarItem_Click()
    GrdItens.Enabled = True
    PanAltUnidade.Visible = False
    fraDevolucao.Enabled = True
    CmdGravar.Enabled = True
    CmdSair.Enabled = True
    CmdAltUnidade.Enabled = True
    
    If XFF_FATOR = 0 Then XFF_FATOR = 1
    GrdItens.Columns("Un.") = CboUnidadeFornecimento.Text
    GrdItens.Columns("Quantidade Recebida") = GrdItens.Columns("Quantidade Recebida") / XFF_FATOR
    GrdItens.Columns("Quantidade já devolvida") = GrdItens.Columns("Quantidade já devolvida") / XFF_FATOR
    GrdItens.Columns("Quantidade a devolver") = GrdItens.Columns("Quantidade a devolver") / XFF_FATOR
    GrdItens.Columns("Valor Unitário") = GrdItens.Columns("Valor Unitário") * XFF_FATOR
    GrdItens.Columns("ValUnitDistribuido") = GrdItens.Columns("ValUnitDistribuido") * XFF_FATOR
End Sub

Private Sub CmdGravar_Click()

'    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLL_CODITEM As Long
    Dim XLF_QUANTIDADE As Double
    Dim XLO_DEVOLUCAO As adodb.Recordset
    Dim XLO_ITEM      As adodb.Recordset
    Dim XLO_CONSIGNACAO As adodb.Recordset
    Dim XLT_NUMDOC As String
    Dim XLL_ENTRADA             As Long         'CODIGO DA ENTRADA
    Dim XLL_CODCONSIGNA     As Long
    Dim XLF_ENTCONSIGNA     As Double
    Dim XLF_SAICONSIGNA     As Double
    Dim XLF_NOVENTCONSIG    As Double
    Dim XLL_CONTAPARAMETRO  As Long
    
    If funChecarCampos Then Exit Sub
    Screen.MousePointer = vbHourglass

    'Prepara vetor de parâmetro do calculo do custo médio porque o beócio do Farias
    'vinculou a rotina de calculo a um vetor com posições determinadas
    Dim VLV_PARAMETROS As New XArray
    VLV_PARAMETROS.ReDim 0, 0, 0, 14
    VLV_PARAMETROS.Clear
    XLL_CONTAPARAMETRO = 0
    
    'Atualizar no vetor a ultima alteração efetuada
    GrdItens.MoveLast
    GrdItens.MoveFirst
    
    Conexao.BeginTrans

    XLL_ENTRADA = CboNotas.BoundText
    If XInserir = "I" Then
    'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
        XLO_DEVOLUCAO.AddNew
    'Os campos que só serão gravados uma vez podem ser colocados aqui
    'DADOS DA NOTA
        XLO_DEVOLUCAO!sama_dt_Saida = DtpDTMovimento.Value
        'Esta saindo do almoxarifado que esta para o fornecedor
        XLO_DEVOLUCAO!cere_cd_PcrOrigem = XFT_CODALMOXARIFADO
        XLO_DEVOLUCAO!focl_cd_forncli = DatFornecedor.Recordset!focl_cd_forncli
        XLO_DEVOLUCAO!sama_nr_NotaFiscal = DatNotas.Recordset!enma_nr_NotaFiscal
        XLO_DEVOLUCAO!sama_nr_serie = DatNotas.Recordset!enma_nr_Serie
        XLO_DEVOLUCAO!sama_cd_NaturezaDocumento = "2"
        XLO_DEVOLUCAO!sama_nr_Requisicao = TxtNRequisicao.Text
        XLO_DEVOLUCAO!enma_nr_Ordem = XLL_ENTRADA
    Else    'Alteração
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & Chave
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
    End If

    'VALORES
    XLO_DEVOLUCAO!sama_vl_TotalSaida = funValorNFDevolucao
    XLO_DEVOLUCAO!func_cd_operador = func_cd_operador
    XLO_DEVOLUCAO.Update

'Colocar esta condição se precisar setar o registro criado
'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    Chave = XLO_DEVOLUCAO!sama_nr_Ordem
    XLO_DEVOLUCAO.Close
    Set XLO_DEVOLUCAO = Nothing

'GRAVA ITENS

'SQL para ATUALIZAR SALDO DE MATERIAIS CONSIGNADOS
    XGT_SQL = "SELECT * FROM consignacoes "
    SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico
'SELECIONA LISTA DE ITENS
    'Colunas do GRID
    ' 0 - Código Material
    ' 1 - Material
    ' 2 - Natureza
    ' 3 - Un.
    ' 4 - Quantidade Recebida
    ' 5 - Quantidade já devolvida
    ' 6 - Quantidade a devolver
    ' 7 - mate_cd_reduzido
    ' 8 - Valor Unitário
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & Chave
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    
    For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
        XGT_SQL = "mate_cd_Reduzido=" & VFV_ITENS(XGI_INDICE, 7) & _
                  " AND itsa_cd_NaturezaItem='" & VFV_ITENS(XGI_INDICE, 2) & "'"
        XLO_ITEM.Filter = XGT_SQL
        If CSng(VFV_ITENS(XGI_INDICE, 6)) > 0 Then
            If XLO_ITEM.RecordCount = 0 Then
                XLO_ITEM.AddNew
                XLO_ITEM!sama_nr_Ordem = Chave
                XLO_ITEM!mate_cd_Reduzido = VFV_ITENS(XGI_INDICE, 7)
                XLO_ITEM!itsa_cd_NaturezaItem = VFV_ITENS(XGI_INDICE, 2)
                XLO_ITEM!itsa_cd_Movestoque = FunPegaGuardaUltimo("E")
            End If
            XLF_QUANTIDADE = FunConvUnPdForn(VFV_ITENS(XGI_INDICE, 7), VFV_ITENS(XGI_INDICE, 3), CDbl(VFV_ITENS(XGI_INDICE, 6)))
            XLO_ITEM!unfo_cd_UnidadeFornecimento = XFT_UNPADRAO
            'O valor unitário deve ser valor de compra + ipi + frete + seguros - desconto ???
            'proporcional ao valor do item ???
            'ESTA SENDO GRAVADO O VALOR UNITARIO DISTRIBUIDO (COM IPI E OUTROS VALORES)
            XLO_ITEM!itsa_vl_Unitario = CDbl(VFV_ITENS(XGI_INDICE, 11)) / XFF_FATOR
            XLO_ITEM!itsa_vl_QuantSaida = XLF_QUANTIDADE
            XLO_ITEM!itsa_vl_CustoIndexador = 0
            XLO_ITEM!itsa_dt_Movimento = DtpDTMovimento.Value
            XLO_ITEM.Update
            
            XLL_CODITEM = XLO_ITEM!itsa_cd_Codigo
        Else
            If XLO_ITEM.RecordCount <> 0 Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
        'Preparação do vetor de parâmetros para calculo do saldo médio
        If CDbl(VFV_ITENS(XGI_INDICE, 6)) > 0 Then
            If VLV_PARAMETROS.UpperBound(1) <> 0 Or VLV_PARAMETROS(0, 3) <> Empty Then
                VLV_PARAMETROS.Insert 1, VLV_PARAMETROS.UpperBound(1) + 1
            End If
            VLV_PARAMETROS(XLL_CONTAPARAMETRO, 3) = VFV_ITENS(XGI_INDICE, 3)
            VLV_PARAMETROS(XLL_CONTAPARAMETRO, 4) = VFV_ITENS(XGI_INDICE, 6)
            VLV_PARAMETROS(XLL_CONTAPARAMETRO, 5) = VFV_ITENS(XGI_INDICE, 8)
            VLV_PARAMETROS(XLL_CONTAPARAMETRO, 9) = VFV_ITENS(XGI_INDICE, 7)
'            VLV_PARAMETROS(XGI_INDICE, 10) = "I"  'Definir se entra
'            VLV_PARAMETROS(XGI_INDICE, 11) = 0
            VLV_PARAMETROS(XLL_CONTAPARAMETRO, 14) = VFV_ITENS(XGI_INDICE, 2)
            XLL_CONTAPARAMETRO = XLL_CONTAPARAMETRO + 1
        
            'Atualizar saldo de materiais consignados
            'seleciona consignacao
            XLO_CONSIGNACAO.Filter = "focl_cd_fornCli= " & CboFornecedor.BoundText & _
                " AND enma_nr_ordem = " & XLL_ENTRADA & " AND mate_cd_reduzido = " & _
                VFV_ITENS(XGI_INDICE, 7) & " AND iten_cd_codigo=" & XLL_CODITEM
            If Not XLO_CONSIGNACAO.EOF Then
                'pega o codigo da consignacao
                XLL_CODCONSIGNA = XLO_CONSIGNACAO!cons_nr_Ordem
                'pega a qt de entrada
                XLF_ENTCONSIGNA = XLO_CONSIGNACAO!cons_vl_QuantEntrada
                'PEGA A QT DE SAIDA
                XLF_SAICONSIGNA = FunConverteUnContrPadrao(VFV_ITENS(XGI_INDICE, 7), _
                        VFV_ITENS(XGI_INDICE, 3), VFV_ITENS(XGI_INDICE, 6))
                'PEGA A NOVA QT DE ENTRADA
                XLF_NOVENTCONSIG = XLF_ENTCONSIGNA - XLF_SAICONSIGNA
                'ATUALIZA CONSIGNAÇÃO
                XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantEntrada = " & _
                    XLF_NOVENTCONSIG & " WHERE mate_cd_Reduzido = " & _
                    VFV_ITENS(XGI_INDICE, 7) & " AND focl_cd_FornCli=" & _
                    CboFornecedor.BoundText & " AND iten_cd_Codigo=" & _
                    XLL_CODITEM & " AND enma_nr_Ordem=" & _
                    XLL_ENTRADA
                Conexao.Execute XGT_SQL
            End If
        End If
    Next

    XLO_ITEM.Close
    Set XLO_ITEM = Nothing
    XLO_CONSIGNACAO.Close
    Set XLO_CONSIGNACAO = Nothing
    

    'Grava Contabilização
    Call subContabilidade
    
    'grava financeiro
    Call subGravaFinanceiro(Chave)
    
'atualiza saldo do material e Custo Medio
'    If XInserir = "I" Then
'        If DtpDTMovimento.Value = XFD_ULTENTRADA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
'            SubInclusaoSalCMEntrada XGT_ESTOQUEENTRADA, LblValorTotal.Caption, False, _
'                             0, 0, 0, _
'                             0, 0, 0, _
'                             VLV_PARAMETROS, XFT_CODALMOXARIFADO, DtpDTMovimento.Value
'        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
'            SubSaldoCMTotal VLV_PARAMETROS
'        End If
'    Else
        SubSaldoCMTotal VLV_PARAMETROS, False, DtpDTMovimento.Value
'    End If
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault
    Unload Formulario

    Exit Sub

TrataErro:
    Conexao.RollbackTrans

    funTrataErros (ComMensagem)
    Screen.MousePointer = vbDefault

End Sub
Public Sub subGravaFinanceiro(XLL_CODDEVOLUCAO As Variant)
'variaveis
    Dim XLO_QUALIFIN As adodb.Recordset  'RecordSet para tabelas do Qualifin
    Dim XLL_FATURA As Long              'Número da Fatura no Qualifin
    Dim XLL_CONT As Integer             'Contador de registros
    Dim XLI_X As Integer                'Usado para FOR NEXT
    Dim XLI_CODTIPODOC As Integer       'CÓDIGO DO TIPO DE DOCUMENTO
    Dim XLL_CODNOTA As Long             'Número da NF no Qualifim
    Dim XLT_DISTRIBUIDO As String       'Identificar se o faturamento é distribuído ou não
    Dim XLT_SQL As String               'Variável para descrever strings sql
    Dim XLT_NUMDOC As String
    Dim XLL_NUMFATORIGINAL As Long      'Número da fatura original no Qualifin
    Dim XLL_NUMNOTAQUALIFIN As Long     'Código do registro da NF no Qualifin
    Dim XLT_NUMDOCRECEBIMENTO As String 'Número do documento de recebimento da DUPLICATA da NF no Qualifin
    Dim VLX_CONTCAT     As New XArrayDB
    Dim XLT_CONTCAT     As String
    Dim XLL_NUMDUP As Long      'Número de Duplicatas da fatura original
    Dim XLF_TOTFAT As Double    'Valor total da fatura original
    Dim XLF_PERCDUP As Double   'Percentual da duplicata
    Dim XLT_CODDUP As String    'Código automático da duplicata
    
    'CASO O SISTEMA FINANCEIRO ESTEJA INTERLIGADO
    If XGB_PQUALIFIN Then
        
         'Pedir confirmação para envio dos dados
        If LblNFFinan.Caption = "" Then
'            If (MsgBox("Confirma emissão da Nota Fiscal de Devolução para o QualiFin ?", vbQuestion + vbYesNo, "ATENÇÃO")) = vbNo Then
'                Exit Sub
'            End If
        Else
'            If (MsgBox("Esta Glosa já havia sido exportada para o QualiFin, Deseja atualizar valores ?", vbQuestion + vbYesNo, "ATENÇÃO")) = vbNo Then
'                Exit Sub
'            End If
            'Pegar o Código da NF
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & LblNFFinan.Caption, Estatico
            'Exclui o arquivo existente para gravar o novo
            Conexao.Execute _
              "DELETE Distribuicao WHERE nofi_cd_NotaFiscal = " & CStr(XLO_QUALIFIN!nofi_cd_notafiscal)
            Conexao.Execute _
              "DELETE Duplicatas WHERE dupl_nr_fatura = " & CStr(XLO_QUALIFIN!nofi_nr_fatura)
            Conexao.Execute _
              "DELETE NotasFiscais WHERE nofi_nr_fatura = " & CStr(XLO_QUALIFIN!nofi_nr_fatura)
            XLO_QUALIFIN.Close
        End If
       '*****************************************
        
        'Prepara Distribuição
        GrdItens.MoveFirst
        VLX_CONTCAT.ReDim 0, 0, 0, 2
        XLL_CONT = 0
        XLT_DISTRIBUIDO = "N"
        Do While Not GrdItens.EOF
            'Achar a categoria para definir o CR
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Materiais WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido"), Estatico
            XLT_CONTCAT = funContCat(XLO_QUALIFIN!cate_cd_categoria)
            XLO_QUALIFIN.Close
            If XLL_CONT = 0 Then
                XLB_ACHOU = False
            Else
                XLB_ACHOU = False
                For XLI_X = 0 To (XLL_CONT - 1)
                    If VLX_CONTCAT(XLI_X, 0) = XLT_CONTCAT Then
                        XLB_ACHOU = True
                        subSetaVal VLX_CONTCAT, XLI_X, 1, (VLX_CONTCAT(XLI_X, 1) + CDbl(GrdItens.Columns("ValUnitDistribuido")) * CDbl(GrdItens.Columns("Quantidade a devolver")))
                    End If
                Next
            End If
            If Not XLB_ACHOU Then
                XLL_CONT = XLL_CONT + 1
                VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                subSetaVal VLX_CONTCAT, XLI_X, 0, XLT_CONTCAT
                subSetaVal VLX_CONTCAT, XLI_X, 1, CDbl(GrdItens.Columns("ValUnitDistribuido")) * CDbl(GrdItens.Columns("Quantidade a devolver"))
            End If
            GrdItens.MoveNext
        Loop
        GrdItens.MoveFirst
        If XLL_CONT > 1 Then
            XLT_DISTRIBUIDO = "S"
        End If
        
        'GERA O NOVO Nº DA FATURA PARA o QUALIFIN
        XLL_FATURA = FunPegaGuardaUltimo("F")
    
        'CÓDIGO DO TIPO DE DOCUMENTO 'DEVOLUCAO FORNECEDOR'
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM TipoDocumentos WHERE tido_tx_Sigla= 'NFDE'", Estatico
        XLI_CODTIPODOC = XLO_QUALIFIN!tido_cd_tipodoc
        XLO_QUALIFIN.Close
        Set XLO_QUALIFIN = Nothing
    
        'Pegar o Código da NF de Origem
        XLL_NUMNOTAQUALIFIN = DatNotas.Recordset.Fields("nofi_cd_NotaFiscal")
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & Str(XLL_NUMNOTAQUALIFIN), Estatico
        XLL_NUMFATORIGINAL = XLO_QUALIFIN!nofi_nr_fatura
        XLO_QUALIFIN.Close
        Set XLO_QUALIFIN = Nothing
                
        'NOTA FISCAL -  INCLUSÃO OU ALTERAÇÃO
        XGT_SQL = "SELECT * FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa & _
                  " AND nofi_cd_NotaFiscal = -1"
        SubQOpenRecordset XLO_QUALIFIN, XGT_SQL, Dinamico
        XLO_QUALIFIN.AddNew
        Set XLO_QUALIFIN = Nothing
        
        XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
        
        XLO_QUALIFIN!nofi_tx_tipomov = "E"
        XLO_QUALIFIN!nofi_tx_Status = "R"
        XLO_QUALIFIN!nofi_nr_documento = XLT_NUMDOC
        XLO_QUALIFIN!focl_cd_forncli = CboFornecedor.BoundText
        XLO_QUALIFIN!nofi_tx_serie = "U"
        XLO_QUALIFIN!tido_cd_tipodoc = XLI_CODTIPODOC
        XLO_QUALIFIN!nofi_dt_entrada = DtpDTMovimento.Value
        XLO_QUALIFIN!nofi_dt_emissao = DtpDTMovimento.Value
        XLO_QUALIFIN!nofi_tx_historico = Left(("DEVOLUÇÃO A FORNECEDOR  REFERENTE FATURA " & CStr(XLL_NUMFATORIGINAL)), 60)
        XLO_QUALIFIN!nofi_vl_valor = CDbl(LblValTotNFD.Caption)
        XLO_QUALIFIN!nofi_tx_distribuir = XLT_DISTRIBUIDO
        XLO_QUALIFIN!nofi_nr_fatura = XLL_FATURA
        XLO_QUALIFIN!nofi_tx_tipofatura = "2"
        XLO_QUALIFIN!empr_cd_empresa = PCodEmpresa
        XLO_QUALIFIN!nofi_cd_NotaGlosaDev = XLL_NUMNOTAQUALIFIN
        XLO_QUALIFIN!nofi_tx_PendEstoque = "N"
    
        XLO_QUALIFIN.Update
    
        XLL_CODNOTA = XLO_QUALIFIN!nofi_cd_notafiscal
        XLO_QUALIFIN.Close
        Set XLO_QUALIFIN = Nothing
        
        'Gravar número da nota de glosa (Financeiro) na Saída do Sistema de Estoque
        Conexao.Execute _
          "UPDATE SaidaMateriais SET " & _
                      "nofi_cd_NotaFiscal = " & CStr(XLL_CODNOTA) & _
               "WHERE  sama_nr_ordem = " & CStr(XLL_CODDEVOLUCAO)
        
        'Gravar número da nota de glosa na fatura original
        Conexao.Execute _
          "UPDATE NotasFiscais SET " & _
                      "nofi_cd_NotaGlosaDev = " & CStr(XLL_CODNOTA) & _
               "WHERE  nofi_cd_notafiscal = " & CStr(XLL_NUMNOTAQUALIFIN) & " AND " & _
                      "empr_cd_empresa = " & CStr(PCodEmpresa)
        
        'Grava Duplicata
        XLT_NUMDOCRECEBIMENTO = Format(FunPegaGuardaUltimo("PR"), "A00000")
        
        SubQOpenRecordset XLO_QUALIFIN, "SELECT count(dupl_nr_duplicata) AS NumDup, sum(dupl_vl_valor) AS TotFat FROM duplicatas WHERE dupl_nr_fatura =" & Str(XLL_NUMFATORIGINAL), Estatico
        XLL_NUMDUP = XLO_QUALIFIN!NumDup
        XLF_TOTFAT = XLO_QUALIFIN!TotFat
        XLO_QUALIFIN.Close
        Set XLO_QUALIFIN = Nothing
        
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM duplicatas WHERE dupl_nr_fatura =" & Str(XLL_NUMFATORIGINAL), Dinamico
        Do While Not XLO_QUALIFIN.EOF
            XLF_PERCDUP = CDbl(LblValTotNFD.Caption) * XLO_QUALIFIN!dupl_vl_valor / XLF_TOTFAT
            XLT_CODDUP = XLO_QUALIFIN!dupl_nr_duplicata
            'Grava duplicata do documento Novo
            XLT_SQL = "INSERT INTO Duplicatas (dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,coco_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_tx_DocPagRec)" & _
                  " VALUES ('" & XLT_CODDUP & "' ," & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & "," & Str(XLF_PERCDUP) & ",'R','6'," & XGI_CONTACORRENTE & ",'C'," & XLL_FATURA & ", '" & XLT_NUMDOCRECEBIMENTO & "')"
            Conexao.Execute XLT_SQL
            
            'Altera Duplicata no documento Original
            XLO_QUALIFIN!dupl_vl_valor = XLO_QUALIFIN!dupl_vl_valor + XLO_QUALIFIN!dupl_vl_GlosaDevolucao - XLF_PERCDUP
            XLO_QUALIFIN!dupl_vl_GlosaDevolucao = XLF_PERCDUP
            XLO_QUALIFIN.Update
            
            XLO_QUALIFIN.MoveNext
        Loop
        XLO_QUALIFIN.Close
        Set XLO_QUALIFIN = Nothing
        
        'Grava distribuição
        'A distribuição esta sendo feita pelas Contas Contabéis dos MAteriais e CR do almoxarifado
        For XLI_X = 0 To (XLL_CONT - 1)
            XLT_SQL = "INSERT INTO Distribuicao (cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                    " VALUES ('" & XFT_CODALMOXARIFADO & "','" & VLX_CONTCAT(XLI_X, 0) & "'," & Str(VLX_CONTCAT(XLI_X, 1)) & "," & XLL_CODNOTA & ")"
            Conexao.Execute XLT_SQL
        Next
        
        'Altera Distribuição no documento Original
        For XLI_X = 0 To (XLL_CONT - 1)
            Conexao.Execute _
                "UPDATE Distribuicao SET " & _
                     "dist_vl_valor = dist_vl_valor + dist_vl_GlosaDevolucao - " & Str(VLX_CONTCAT(XLI_X, 1)) & ", " & _
                     "dist_vl_GlosaDevolucao = " & Str(VLX_CONTCAT(XLI_X, 1)) & _
                "WHERE nofi_cd_notafiscal = " & CStr(XLL_NUMNOTAQUALIFIN) & " AND " & _
                      "cere_cd_PCR = '" & XFT_CODALMOXARIFADO & "' AND " & _
                      "plco_cd_Conta = '" & VLX_CONTCAT(XLI_X, 0) & "'"
        Next
        
        
    End If
End Sub
Public Function funValorUnitario(XLF_VLUNITEMMOV As Double, _
                                 XLF_VLQTITEMMOV As Double, _
                                 XLF_VLIPITEMMOV As Double, _
                                 XLI_RESULTADO As Integer) As Double
'PARAMETROS
    'XLF_VLUNITEMMOV => VALOR UNITARIO INFORMADO
    'XLF_VLQTITEMMOV => QUANTIDADE FORNECIDA
    'XLF_VLIPITEMMOV => PERCENTUAL DO IPI INFORMADO
    'XLI_RESULTADO   => QUAL O TIPO DE RESULTADO: 0 - VALOR UNITARIO,  1- PERCENTUAL DE COMPROMETIMENTO
    
'VARIAVEIS
    Dim XLF_VLNOTAIPI   As Double
    Dim XLF_VLTOTNOTA   As Double
    Dim XLF_VLITEMMOV   As Double
    Dim XLF_PCITEMMOV   As Double
    Dim XLF_VLUNITITEM  As Double

'CALCULO DO VL MERC + VL IPI DA NOTA
    XLF_VLNOTAIPI = CDbl(LblVlMercadoria(1).Caption) + CDbl(LblIpi(1).Caption)
    
'CALCULO DO VALOR TOTAL DA NOTA
    XLF_VLTOTNOTA = (CDbl(LblVlMercadoria(1).Caption) + CDbl(LblFrete(1).Caption) + _
                     CDbl(LblSeguro(1).Caption) + CDbl(LblOutrasDespesas(1).Caption) + _
                     CDbl(LblIpi(1).Caption)) - CDbl(LblDescontos(1).Caption)
    
'CALCULOS
    XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) * _
                            (XLF_VLIPITEMMOV / 100))
    XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
    XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
    If XLI_RESULTADO = 0 Then
        funValorUnitario = XLF_VLUNITITEM
    Else
        funValorUnitario = XLF_PCITEMMOV / XLF_VLQTITEMMOV
    End If
End Function


Private Sub CmdLimpaFornecedor_Click()
    CboFornecedor.BoundText = ""
End Sub

Private Sub CmdLimpaNotas_Click()
    CboNotas.BoundText = ""
    
End Sub


Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub CmdSairItem_Click()
    GrdItens.Enabled = True
    PanAltUnidade.Visible = False
    fraDevolucao.Enabled = True
    CmdGravar.Enabled = True
    CmdSair.Enabled = True
    CmdAltUnidade.Enabled = True
End Sub

Private Sub DtpDTMovimento_Change()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
'CHECA SALDO DO MATERIAL
'ENTRADA
    XFB_CHECASALDO = True
    If GrdItens.Columns(0) = "" Then
        Exit Sub
    End If
    If DtpDTMovimento.Value < CVDate(LblDtConsumo.Caption) Then
        MsgBox "A data de devolução não pode ser menor que a data de Entrega do Material", vbCritical + vbOKOnly, "ATENÇÃO"
        DtpDTMovimento.Value = CVDate(LblDtConsumo.Caption)
        Exit Sub
    End If
    GrdItens.MoveFirst
    Do While Not GrdItens.EOF
        '===================================================================================================
        XLF_QTDNORMAL = GrdItens.Columns("Quantidade a devolver")
        XLF_QTDDOADO = 0
        XLF_QTDCONSIGNADO = 0
        If funChecaSaldo("S", _
                         DtpDTMovimento.Value, _
                         DtpDTMovimento.Value, _
                         XFT_CODALMOXARIFADO, _
                         CLng(Chave), _
                         GrdItens.Columns("Código Material"), _
                         GrdItens.Columns("Material"), _
                         GrdItens.Columns("Un."), _
                         GrdItens.Columns("mate_cd_reduzido"), _
                         XLF_QTDNORMAL, _
                         XLF_QTDDOADO, _
                         XLF_QTDCONSIGNADO) Then
            XFB_CHECASALDO = False
            Exit Sub
        End If
        GrdItens.MoveNext
    Loop
End Sub


Private Sub Form_Activate()
    Set Formulario = FrmDevFornecedor
    Formulario.Top = 1000
    Formulario.Left = 0
    If XInserir = "I" Then
        FrmDevFornecedor.Caption = FrmDevFornecedor.Caption & " - Inclusão"
        subPrepararInsercao
        TxtNRequisicao.SetFocus
    ElseIf XInserir = "A" Or XInserir = "C" Then
        FrmDevFornecedor.Caption = FrmDevFornecedor.Caption & " - Alteração"
        SubPreencheCampos
    End If
End Sub
Function funProvisiona(XLT_TIPO As String) As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLB_CHECK As Boolean
    Dim XLT_INSERIRTEMP As String
    Dim XLV_CHAVETEMP As Variant
    Dim XLD_VENCIMENTO As Date
    Dim XLT_MENS        As String
    
    XLB_PROVISIONA = True
    XLB_CHECK = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(DtpDTMovimento.Value) <> "A" Then
            XLT_MENS = "Não é possível cadastrar/alterar a Devolução para fornecedor nesta data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
            XLB_CHECK = False
        End If
    
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        While IsNull(DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornecedor.Recordset.Fields("plco_cd_ContaCusto") = ""
            XLV_CHAVETEMP = Chave
            XLT_MENS = "O fornecedor não possui Conta Passivo para provisão." _
                    + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro da nota."
            If MsgBox(XLT_MENS, vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
                XLB_PROVISIONA = False
                XLB_CHECK = False
                Exit Function
            End If
            Pessoa = DatFornecedor.Recordset.Fields("focl_tx_Tipo")
            FornClie = DatFornecedor.Recordset.Fields("focl_tx_classe")
            
            XFormForn = "FrmNotasFiscais"
            XLT_INSERIRTEMP = XInserir
            XInserir = "A"
            Chave = DatFornecedor.Recordset.Fields("focl_cd_forncli")
            FrmFornecedores.TxtCgc = DatFornecedor.Recordset.Fields("focl_tx_cgccpf")
            FrmFornecedores.Show 1
            XInserir = XLT_INSERIRTEMP
            Set Formulario = FrmDevFornecedor
            'Reconectar
            XGT_SQL = DatFornecedor.RecordSource
            subConectarControleDadosNV DatFornecedor, XGT_SQL, Estatico
            FrmDevFornecedor.CboFornecedor.BoundText = Chave
            DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
            'Checar se a conta foi preenchida, se não - não contabiliza
            Chave = XLV_CHAVETEMP
            If IsNull(DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornecedor.Recordset.Fields("plco_cd_ContaCusto") = "" Then
                XLB_PROVISIONA = False
                XLB_CHECK = False
                Exit Function
            End If
        Wend
    End If
    
    If XLT_TIPO = "C" Then
        funProvisiona = XLB_CHECK
    Else
        funProvisiona = XLB_PROVISIONA
    End If
End Function


Function funValorNFDevolucao() As Double
    Dim XLF_TOTAL As Double

    XLF_TOTAL = 0
    For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
        If CDbl(VFV_ITENS(XGI_INDICE, 6)) > 0 Then
            XLF_TOTAL = XLF_TOTAL + (VFV_ITENS(XGI_INDICE, 6) * VFV_ITENS(XGI_INDICE, 11))
        End If
    Next
    funValorNFDevolucao = XLF_TOTAL
End Function

Private Sub subPreencherGRID()
    Dim XLT_SQL As String
    Dim XLO_CHECK As adodb.Recordset
    Dim XLO_CHECKUN As adodb.Recordset
    Dim XLT_UNIDADECONTROLE As String
    Dim XLD_VALOR As Double
    Dim XLL_LINHA As Long
    
    XLT_SQL = "SELECT * FROM consEstEntradaMateriais WHERE enma_nr_Ordem = " _
              & CboNotas.BoundText
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If Not XLO_CHECK.EOF Then
        XFL_ENTRADA = XLO_CHECK!enma_nr_Ordem
        LblVlMercadoria(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_ValorMercadoria), 2)
        If XLO_CHECK!enma_tx_FreteFob = "S" Then
            LblFrete(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!frfo_vl_Frete), 2)
        Else
            LblFrete(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_Frete), 2)
        End If
        LblSeguro(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_Seguro), 2)
        LblOutrasDespesas(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_OutrasDespesas), 2)
        LblDescontos(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_Desconto), 2)
        LblIpi(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_CHECK!enma_vl_Ipi), 2)
        'LblNFFinan.Caption = FunNulo(XLO_CHECK!nofi_cd_NotaFiscal)
        XLD_DTCONSUMO = XLO_CHECK!enma_dt_Entrada
        LblDtConsumo.Caption = Format(XLO_CHECK!enma_dt_Entrada, "dd/mm/yy")
        LblSubTotal(1).Caption = Format((CDbl(LblVlMercadoria(1).Caption) + CDbl(LblIpi(1).Caption)), "standard")
        LblValorTotal.Caption = Format((CDbl(LblVlMercadoria(1).Caption) + CDbl(LblFrete(1).Caption) + _
                     CDbl(LblSeguro(1).Caption) + CDbl(LblOutrasDespesas(1).Caption) + _
                     CDbl(LblIpi(1).Caption)) - CDbl(LblDescontos(1).Caption), "standard")
        
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
    Else
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        MsgBox "Nota Fiscal Não Cadastrada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    XLT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " _
              & CboNotas.BoundText & " ORDER BY mate_cd_Reduzido"
    subCarregaVetor XLT_SQL, Array("CodReduzido", "mate_tx_NomeGenerico", "iten_cd_NaturezaItem", "unfo_cd_UnidadeFornecimento", _
                                         "iten_vl_QuantItem", "", "", "mate_cd_reduzido", "iten_vl_UnitarioItem", "iten_vl_QuantItem", "iten_vl_PercIPI", ""), _
                    VFV_ITENS, GrdItens
    
    GrdItens.MoveFirst
    
    'Definir Quantidade já recebida
    Do While Not GrdItens.EOF
        XLL_LINHA = GrdItens.row
        If GrdItens.Columns("Quantidade Recebida") = "" Then   'Quantidade Recebida
            GrdItens.Columns("Quantidade Recebida") = 0
        End If
        If GrdItens.Columns("QtdOriginal") = "" Then   'Quantidade Original - na alteração de uma NF
            GrdItens.Columns("QtdOriginal") = 0
        End If
        GrdItens.Columns("ValUnitDistribuido") = funValorUnitario(GrdItens.Columns("Valor Unitário"), GrdItens.Columns("QtdOriginal"), GrdItens.Columns("Valor IPI"), 0)
        
        'Fazer um SQL com SUM para pegar quantidade já devolvida
        'O número da NF de entrada esta registrada em
        'Partindo do pre-suposto que esta devolvendo sempre na unidade padrao de fornecimento
        XLT_SQL = "SELECT * FROM ConsESTItensDevFornecedor WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND enma_nr_Ordem = " & CboNotas.BoundText
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        XLD_VALOR = 0
        If Not XLO_CHECK.EOF Then
            'Já traz a quantidade já devolvida na Unidade de Fornecimento
            XLD_VALOR = XLO_CHECK!TotQTD
            'Pegar a Unidade padrão para o item que será totalizado
            XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND unfo_bl_UnidadeFornecimento = 'S'"
            SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
            If Not XLO_CHECKUN.EOF Then
                XLT_UNIDADECONTROLE = XLO_CHECKUN!unfo_cd_UnidadeFornecimento
                XLO_CHECKUN.Close
                Set XLO_CHECKUN = Nothing
                'Checar se o grid esta com a unidade padrão, senão converter
                If GrdItens.Columns("Un.") <> XLT_UNIDADECONTROLE Then
                    XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND unfo_cd_unidadefornecimento = '" & GrdItens.Columns("Un.") & "'"
                    SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
                    GrdItens.Columns("Quantidade Recebida") = CSng(GrdItens.Columns("Quantidade Recebida")) * XLO_CHECKUN!unfo_vl_unidadeFornecimento
                    GrdItens.Columns("Valor Unitário") = CSng(GrdItens.Columns("Valor Unitário")) / XLO_CHECKUN!unfo_vl_unidadeFornecimento
                    GrdItens.Columns("Un.") = XLT_UNIDADECONTROLE
                End If
            Else
                XLO_CHECKUN.Close
                Set XLO_CHECKUN = Nothing
            End If
        End If
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        GrdItens.Columns("Quantidade já devolvida") = XLD_VALOR
        
        'Na inserção de uma nota preenche a quantidade com o saldo
        GrdItens.Columns("Quantidade a devolver") = CSng(GrdItens.Columns("Quantidade Recebida")) - XLD_VALOR
        If XInserir = "A" Or XInserir = "C" Then
            'Prencher com dados gravados
            XLT_SQL = "SELECT * FROM ConsESTitensSaidasQTDpd WHERE sama_nr_ordem = " & Chave & " AND mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido")
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            If Not XLO_CHECK.EOF Then
                If GrdItens.Columns("Un.") <> XLT_UNIDADECONTROLE Then
                    GrdItens.Columns("Quantidade já devolvida") = CSng(GrdItens.Columns("Quantidade já devolvida")) - XLO_CHECK!TotQTDuf
                    GrdItens.Columns("Quantidade a devolver") = XLO_CHECK!TotQTDuf
                Else
                    GrdItens.Columns("Quantidade já devolvida") = CSng(GrdItens.Columns("Quantidade já devolvida")) - XLO_CHECK!QtdUNForn
                    GrdItens.Columns("Quantidade a devolver") = XLO_CHECK!QtdUNForn
                End If
                GrdItens.Columns("QtdOriginal") = XLO_CHECK!TotQTDup
            Else
                GrdItens.Columns("Quantidade a devolver") = 0
                GrdItens.Columns("QtdOriginal") = 0
            End If
            XLO_CHECK.Close
            Set XLO_CHECK = Nothing
            
        End If
        
        GrdItens.MoveNext
    Loop
    LblValTotNFD.Caption = Format(funValorNFDevolucao, "standard")
    GrdItens.Enabled = True
    GrdItens.ReBind
    GrdItens.MoveFirst
    GrdItens.SetFocus
End Sub

Private Sub Form_Load()
    Dim XLO_ULTENTRADA As adodb.Recordset
    Dim XLT_SQL As String
    'Ajustar a Tela à resolução do monitor
    FrmDevFornecedor.Top = Int(Resolucaoy - FrmDevFornecedor.Height) / 2
    FrmDevFornecedor.Left = Int(ResolucaoX - FrmDevFornecedor.Width) / 2
    
'PEGA ULTIMA ENTRADA PARA DEFINIR ROTINA DE CALCULO DO CUSTO MÉDIO
'    XLT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
'              XFT_CODALMOXARIFADO & "' AND enma_cd_NaturezaDocumento='" & _
'              XGT_ESTOQUEENTRADA & "' ORDER BY enma_dt_Entrada DESC"
'    SubQOpenRecordset XLO_ULTENTRADA, XLT_SQL, Estatico
'    If Not XLO_ULTENTRADA.EOF Then
'        XFD_ULTENTRADA = XLO_ULTENTRADA.Fields("enma_dt_Entrada")
'    Else
'        XFD_ULTENTRADA = Date
'    End If
'    XLO_ULTENTRADA.Close
    
    'seleciona os Fornecedores
    'Usar tabela de ENTRADAS para mostrar só os fornecedores que entraram com NF
    '
    XLT_SQL = "SELECT DISTINCT " & _
                      "dbo.FornClientes.focl_cd_FornCli, dbo.FornClientes.focl_tx_Tipo, " & _
                      "dbo.FornClientes.focl_tx_Fantasia, dbo.FornClientes.focl_tx_RazaoSocial, " & _
                      "dbo.PlCCustoFornCli.plco_cd_ContaCusto, dbo.PlCCustoFornCli.empr_cd_Empresa, " & _
                      "dbo.EntradaMateriais.cere_cd_PcrEntrada " & _
              "FROM   dbo.EntradaMateriais INNER JOIN " & _
                     "dbo.FornClientes ON dbo.EntradaMateriais.focl_cd_FornCli = dbo.FornClientes.focl_cd_FornCli INNER JOIN " & _
                     "dbo.PlCCustoFornCli ON dbo.FornClientes.focl_cd_FornCli = dbo.PlCCustoFornCli.focl_cd_FornCli LEFT OUTER JOIN " & _
                     "dbo.NotasFiscais ON dbo.EntradaMateriais.nofi_cd_notafiscal = dbo.NotasFiscais.nofi_cd_notafiscal " & _
              "WHERE (dbo.EntradaMateriais.enma_cd_NaturezaDocumento = 1 OR " & _
                     "dbo.EntradaMateriais.enma_cd_NaturezaDocumento = 2 OR " & _
                     "dbo.EntradaMateriais.enma_cd_NaturezaDocumento = 3) AND (dbo.NotasFiscais.nofi_tx_status is null OR dbo.NotasFiscais.nofi_tx_status <> 'R') AND " & _
                     "(dbo.PlCCustoFornCli.empr_cd_Empresa = " & PCodEmpresa & ") AND " & _
                     "dbo.EntradaMateriais.cere_cd_pcrentrada = '" & XFT_CODALMOXARIFADO & "' " & _
              "ORDER BY dbo.FornClientes.focl_tx_Fantasia"

    subConectarControleDadosNV DatFornecedor, XLT_SQL, Estatico
End Sub
Private Sub SubPreencheCampos()
    'VARIAVEIS
    Dim XLT_CODMATERIAL As String
    Dim XLL_CODMATATUAL As Long
    Dim XLO_SAIDA       As adodb.Recordset
    Dim XLO_ITENS       As adodb.Recordset

    Screen.MousePointer = vbHourglass
    VFV_ITENS.ReDim 0, 0, 0, GrdItens.Columns.Count - 1
    VFV_ITENS.Clear
    Set GrdItens.Array = VFV_ITENS
    GrdItens.ReBind
    GrdItens.Enabled = True

    XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        CboFornecedor.BoundText = XLO_SAIDA.Fields("focl_cd_FornCli")
        CboNotas.BoundText = FunNulo(XLO_SAIDA.Fields("enma_nr_Ordem"))
        TxtNRequisicao.Text = FunNulo(XLO_SAIDA.Fields("sama_nr_Requisicao"))
        DtpDTMovimento.Value = FunNulo(XLO_SAIDA.Fields("sama_dt_Saida"))
    End If
    LblNFFinan.Caption = CStr(FunNulo(XLO_SAIDA.Fields("nofi_cd_NotaFiscal")))
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    'Call CboNotas_Change
    CboFornecedor.Enabled = False
    CmdLimpaFornecedor.Enabled = False
    CboNotas.Enabled = False
    CmdLimpaNotas.Enabled = False
    TxtNRequisicao.Enabled = False
    DtpDTMovimento.Enabled = False
    LblVlMercadoria(1).Enabled = False
    LblFrete(1).Enabled = False
    LblSeguro(1).Enabled = False
    LblOutrasDespesas(1).Enabled = False
    LblDescontos(1).Enabled = False
    LblIpi(1).Enabled = False
    Screen.MousePointer = vbDefault
    If XInserir = "C" Then
        fraDevolucao.Enabled = False
        GrdItens.Enabled = False
        CmdAltUnidade.Enabled = False
        CmdGravar.Enabled = False
    End If
End Sub

Private Sub GrdItens_AfterUpdate()
    LblValTotNFD.Caption = Format(funValorNFDevolucao, "standard")
End Sub


Private Sub GrdItens_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 6 Then
        If Not IsNumeric(GrdItens.Columns(ColIndex)) Then
            MsgBox "O conteúdo de " & GrdItens.Columns(ColIndex).Caption & " deve ser numérico", vbCritical, "ATENÇÃO"
            Cancel = True
        Else
            If CSng(GrdItens.Columns(6)) > CSng(GrdItens.Columns(4)) - CSng(GrdItens.Columns(5)) Then
                MsgBox "O valor de " & GrdItens.Columns(ColIndex).Caption & " deve ser, no máximo, a diferença da quantidade recebida menos a quantidade já devolvida.", vbCritical, "ATENÇÃO"
                Cancel = True
            End If
            If CSng(GrdItens.Columns(6)) < 0 Then
                MsgBox "O valor de " & GrdItens.Columns(ColIndex).Caption & " deve ser maior ou igual a zero", vbCritical, "ATENÇÃO"
                Cancel = True
            End If
        End If
    End If
End Sub


Private Sub TxtNRequisicao_Change()
'    CmdItens.Enabled = True
End Sub

Private Sub TxtNRequisicao_LostFocus()
    Dim XLT_SQL As String
    Dim XLO_CHECK As adodb.Recordset
    
    XLT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE sama_nr_Requisicao = '" & _
        FunNulo(TxtNRequisicao.Text) & "'"
    
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If Not XLO_CHECK.EOF Then
        If TxtNRequisicao.Text <> "" Then
            MsgBox "Nota Fiscal de Devolução já cadastrada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            TxtNRequisicao.SetFocus
        End If
'    Else
'        TxtCCOrigem.Text = XLO_CHECK!CrDescrOrigem
'        XFT_CCOrigem = XLO_CHECK!CrOrigem
'        XLD_DTCONSUMO = XLO_CHECK!sama_dt_Saida
    End If
    XLO_CHECK.Close
    Set XLO_CHECK = Nothing

End Sub


