VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDevConsumo 
   Caption         =   "Devolução de Consumo"
   ClientHeight    =   5385
   ClientLeft      =   525
   ClientTop       =   1995
   ClientWidth     =   9345
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5385
   ScaleWidth      =   9345
   Begin Threed.SSPanel PanAltUnidade 
      Height          =   2400
      Left            =   2805
      TabIndex        =   13
      Top             =   2100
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
         TabIndex        =   22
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
         TabIndex        =   21
         Top             =   1950
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1920
         TabIndex        =   20
         Text            =   "TxtVlQuantidade"
         Top             =   1140
         Width           =   1575
      End
      Begin VB.TextBox TxtVlCustomedio 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1920
         TabIndex        =   19
         Text            =   "TxtVlCustomedio"
         Top             =   1500
         Width           =   1575
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmDevConsumo.frx":0000
         Height          =   330
         Left            =   1920
         TabIndex        =   18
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
         TabIndex        =   17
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
         TabIndex        =   16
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
         TabIndex        =   15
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
         Left            =   210
         TabIndex        =   14
         Top             =   135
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
      TabIndex        =   5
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
      TabIndex        =   3
      Top             =   5040
      Width           =   1470
   End
   Begin TrueDBGrid70.TDBGrid GrdItens 
      Height          =   3705
      Left            =   75
      TabIndex        =   2
      Top             =   1245
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   6535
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
      Columns(2)._VlistStyle=   112
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "N"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue=   "Comprado"
      Columns(2).ValueItems(0).DisplayValue.vt=   8
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "D"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue=   "Doado"
      Columns(2).ValueItems(1).DisplayValue.vt=   8
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(2)._DefaultItem=   0
      Columns(2).ValueItems(2).Value=   "C"
      Columns(2).ValueItems(2).Value.vt=   8
      Columns(2).ValueItems(2).DisplayValue=   "Consignado"
      Columns(2).ValueItems(2).DisplayValue.vt=   8
      Columns(2).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   3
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
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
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
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=953"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=873"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=74257"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(35)=   "Column(4).Width=1984"
      Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=1905"
      Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=74258"
      Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(41)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(43)=   "Column(5).Width=2117"
      Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=2037"
      Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=74258"
      Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(51)=   "Column(6).Width=1879"
      Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=1799"
      Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=66066"
      Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=66064"
      Splits(0)._ColumnProps(63)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(64)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(66)=   "Column(8).Width=2090"
      Splits(0)._ColumnProps(67)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(8)._WidthInPix=2011"
      Splits(0)._ColumnProps(69)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(8)._ColStyle=74258"
      Splits(0)._ColumnProps(71)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(72)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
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
      _StyleDefs(70)  =   "Named:id=33:Normal"
      _StyleDefs(71)  =   ":id=33,.parent=0"
      _StyleDefs(72)  =   "Named:id=34:Heading"
      _StyleDefs(73)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(74)  =   ":id=34,.wraptext=-1"
      _StyleDefs(75)  =   "Named:id=35:Footing"
      _StyleDefs(76)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(77)  =   "Named:id=36:Selected"
      _StyleDefs(78)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(79)  =   "Named:id=37:Caption"
      _StyleDefs(80)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(81)  =   "Named:id=38:HighlightRow"
      _StyleDefs(82)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(83)  =   "Named:id=39:EvenRow"
      _StyleDefs(84)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(85)  =   "Named:id=40:OddRow"
      _StyleDefs(86)  =   ":id=40,.parent=33"
      _StyleDefs(87)  =   "Named:id=41:RecordSelector"
      _StyleDefs(88)  =   ":id=41,.parent=34"
      _StyleDefs(89)  =   "Named:id=42:FilterBar"
      _StyleDefs(90)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanPedido 
      Height          =   1170
      Left            =   60
      TabIndex        =   1
      Top             =   15
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   2064
      _StockProps     =   15
      ForeColor       =   4210688
      BackColor       =   12632256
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
      Begin VB.TextBox TxtCCOrigem 
         Enabled         =   0   'False
         Height          =   330
         Left            =   1755
         TabIndex        =   11
         Top             =   675
         Width           =   5850
      End
      Begin VB.TextBox TxtNRequisicao 
         Height          =   315
         Left            =   1755
         MaxLength       =   10
         TabIndex        =   8
         Top             =   180
         Width           =   1920
      End
      Begin VB.CommandButton CmdItens 
         Caption         =   "&Preencher Itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   7920
         TabIndex        =   4
         Top             =   495
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   6375
         TabIndex        =   6
         Top             =   165
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CalendarTitleBackColor=   -2147483637
         CalendarTrailingForeColor=   0
         Format          =   63832065
         CurrentDate     =   37410
      End
      Begin VB.Label LblCC 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "C.C. Origem:"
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
         Left            =   600
         TabIndex        =   10
         Top             =   720
         Width           =   1080
      End
      Begin VB.Label LblRequisicao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Nº da Requisição:"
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
         TabIndex        =   9
         Top             =   240
         Width           =   1560
      End
      Begin VB.Label LblDtDevolucao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Left            =   4560
         TabIndex        =   7
         Top             =   225
         Width           =   1725
      End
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
   Begin VB.Label LblValorTotal 
      Caption         =   "LblValorTotal"
      Height          =   285
      Left            =   60
      TabIndex        =   12
      Top             =   5010
      Visible         =   0   'False
      Width           =   2025
   End
End
Attribute VB_Name = "FrmDevConsumo"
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
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro

' Prepara para inclusão
Private Sub subPrepararInsercao()
    TxtCCOrigem.Enabled = False
    TxtNRequisicao.Text = ""
    DtpDTMovimento.Value = Date
'    LblValorTotal.Caption = FormatNumber(0, 4)
'    LblValorTotal.Enabled = False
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

        
    funChecarCampos = True
    If DtpDTMovimento.Value > Date Then
        MsgBox "A Data de Devolução Não pode ser Superior a data Corrente", _
        vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    'A data da devoluçao de consumo não pode ser inferior a data do consumo
    If CVDate(DtpDTMovimento.Value) < XLD_DTCONSUMO Then
        MsgBox "A data da devoluçao de consumo não pode ser inferior a data do consumo (" & Format(XLD_DTCONSUMO, "dd/mm/yyyy") & ")", _
        vbInformation + vbOKOnly, "ATENÇÃO"
        DtpDTMovimento.SetFocus
        Exit Function
    End If
    
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function
'    If VFV_ITENS.UpperBound(1) = 0 Then
'        If VFV_ITENS(0, 0) = Empty Then
'            MsgBox "Deve existir pelo Menos um Item", _
'            vbInformation + vbOKOnly, "ATENÇÃO"
'            Exit Function
'        End If
'    End If
    
'CHECA SALDO DO MATERIAL
    Call DtpDTMovimento_Change
    If Not XFB_CHECASALDO Then
        Exit Function
    End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona() Then
            Exit Function
        End If
    End If
    
    funChecarCampos = False
End Function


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
Function FunConvUnPadrao(XLL_MATERIAL As Long, _
                           XLT_UNFORN As String, _
                            XLF_QUANT As Double) As Double
                            
    Dim XLO_UNIDADE As adodb.Recordset     'QUERY DE INFORMAÇÕES DE UN DOS ITEMS

    'selecao de unidade
    SubQOpenRecordset XLO_UNIDADE, "SELECT * FROM UnidadesFornecimento " & _
                                " WHERE mate_cd_Reduzido = " & XLL_MATERIAL & _
                                " ORDER BY mate_cd_Reduzido", Estatico
    'VERIFICA SE UNIDADE PADRÃO = UNIDADE FORNECIMENTO
    XLO_UNIDADE.Filter = "unfo_bl_UnidadePadrao='S'"
    XFT_UNPADRAO = XLO_UNIDADE.Fields("unfo_cd_UnidadeFornecimento")
    If XFT_UNPADRAO <> XLT_UNFORN Then
        XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNFORN & "'"
        XFF_FATOR = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
        FunConvUnPadrao = XLF_QUANT * XFF_FATOR
    Else
        FunConvUnPadrao = XLF_QUANT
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
        PanPedido.Enabled = False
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
    PanPedido.Enabled = True
    CmdGravar.Enabled = True
    CmdSair.Enabled = True
    CmdAltUnidade.Enabled = True

    GrdItens.Columns("Un.") = CboUnidadeFornecimento.Text
    GrdItens.Columns("Quantidade Recebida") = GrdItens.Columns("Quantidade Recebida") / XFF_FATOR
    GrdItens.Columns("Quantidade já devolvida") = GrdItens.Columns("Quantidade já devolvida") / XFF_FATOR
    GrdItens.Columns("Quantidade a devolver") = GrdItens.Columns("Quantidade a devolver") / XFF_FATOR
    GrdItens.Columns("Valor Unitário") = GrdItens.Columns("Valor Unitário") * XFF_FATOR
End Sub

Private Sub CmdGravar_Click()

'    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLL_CODITEM As Long
    Dim XLF_QUANTIDADE As Double
    Dim XLO_DEVOLUCAO As adodb.Recordset
    Dim XLO_ITEM      As adodb.Recordset
    Dim XLT_NUMDOC    As String
    Dim XLL_CONTA     As Long

    If funChecarCampos Then Exit Sub
    Screen.MousePointer = vbHourglass

    'Prepara vetor de parâmetro do calculo do custo médio porque o beócio do Farias
    'vinculou a rotina de calculo a um vetor com posições determinadas
    Dim VLV_PARAMETROS As New XArray
    VLV_PARAMETROS.ReDim 0, 0, 0, 14
    VLV_PARAMETROS.Clear
    
    'Atualizar no vetor a ultima alteração efetuada
    GrdItens.MoveLast
    GrdItens.MoveFirst
    
    Conexao.BeginTrans

    If XInserir = "I" Then
    'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem= -1"
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
        XLO_DEVOLUCAO.AddNew
    'Os campos que só serão gravados uma vez podem ser colocados aqui
    'DADOS DA NOTA
        XLO_DEVOLUCAO!enma_dt_Entrada = DtpDTMovimento.Value
        'XLO_DEVOLUCAO!cere_cd_PcrEntrada = XFT_CODALMOXARIFADO
        'XLO_DEVOLUCAO!cere_cd_PcrSaida = DatCC.Recordset!cere_cd_Pcr
        'Esta saindo do almoxarifado que esta para o almoxarifado origem da requisição
        XLO_DEVOLUCAO!cere_cd_PcrEntrada = XFT_CODALMOXARIFADO
        XLO_DEVOLUCAO!cere_cd_PcrSaida = XFT_CCOrigem
        XLO_DEVOLUCAO!enma_cd_NaturezaDocumento = "4"
        XLO_DEVOLUCAO!enma_nr_requisicao = TxtNRequisicao.Text
        XLO_DEVOLUCAO!enma_nr_NotaFiscal = Format(XFL_CODDEVOLUCAO, "0000000/") & Format(DtpDTMovimento.Value, "YY")
    Else    'Alteração
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & Chave
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
    End If

    'VALORES
    'Calcular o valor total para gravar aqui
    Call subAtualizaVlTotal
    XLO_DEVOLUCAO!enma_vl_ValorMercadoria = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_DEVOLUCAO!enma_vl_Frete = 0
    XLO_DEVOLUCAO!enma_vl_Seguro = 0
    XLO_DEVOLUCAO!enma_vl_OutrasDespesas = 0
    XLO_DEVOLUCAO!enma_vl_Desconto = 0
    XLO_DEVOLUCAO!enma_vl_Ipi = 0
    XLO_DEVOLUCAO!enma_vl_BaseIcms = 0
    XLO_DEVOLUCAO!enma_vl_Icms = 0
    XLO_DEVOLUCAO!func_cd_operador = func_cd_operador
    XLO_DEVOLUCAO!enma_tx_PossuiAF = "N"
    XLO_DEVOLUCAO!enma_tx_FreteFob = "N"
    XLO_DEVOLUCAO!enma_tx_AplicacaoDireta = "N"
    XLO_DEVOLUCAO.Update

'Colocar esta condição se precisar setar o registro criado
'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    Chave = XLO_DEVOLUCAO!enma_nr_Ordem
    XLO_DEVOLUCAO.Close
    Set XLO_DEVOLUCAO = Nothing

'GRAVA ITENS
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
    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & Chave
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    
    For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
        XGT_SQL = "mate_cd_Reduzido=" & VFV_ITENS(XGI_INDICE, 7) & _
                  " AND iten_cd_NaturezaItem='" & VFV_ITENS(XGI_INDICE, 2) & "'"
        XLO_ITEM.Filter = XGT_SQL
        If CSng(VFV_ITENS(XGI_INDICE, 6)) > 0 Then
            If XLO_ITEM.RecordCount = 0 Then
                XLO_ITEM.AddNew
                XLO_ITEM!enma_nr_Ordem = Chave
                XLO_ITEM!mate_cd_Reduzido = VFV_ITENS(XGI_INDICE, 7)
                XLO_ITEM!iten_cd_NaturezaItem = VFV_ITENS(XGI_INDICE, 2)
                XLO_ITEM!iten_cd_Movestoque = FunPegaGuardaUltimo("E")
            Else
                XLL_CODITEM = XLO_ITEM!iten_cd_Codigo
            End If
            XLO_ITEM!fabr_cd_Codigo = Null
            XLF_QUANTIDADE = FunConvUnPadrao(VFV_ITENS(XGI_INDICE, 7), VFV_ITENS(XGI_INDICE, 3), CDbl(VFV_ITENS(XGI_INDICE, 6)))
            XLO_ITEM!unfo_cd_UnidadeFornecimento = XFT_UNPADRAO
            XLO_ITEM!iten_vl_Unitarioitem = CDbl(VFV_ITENS(XGI_INDICE, 8)) / XFF_FATOR
            XLO_ITEM!iten_vl_QuantItem = XLF_QUANTIDADE
            XLO_ITEM!iten_vl_PercIPI = 0
            XLO_ITEM!iten_tx_ListaAF = ""
            XLO_ITEM!iten_dt_Movimento = DtpDTMovimento.Value
            XLO_ITEM.Update
        Else
            If XLO_ITEM.RecordCount <> 0 Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
        'Preparação do vetor de parâmetros para calculo do saldo médio
        'XLL_CONTA = 0  'q viagem eh essa?
        If CDbl(VFV_ITENS(XGI_INDICE, 6)) > 0 Then
            If VLV_PARAMETROS.UpperBound(1) <> 0 Or VLV_PARAMETROS(0, 10) <> Empty Then
                VLV_PARAMETROS.Insert 1, VLV_PARAMETROS.UpperBound(1) + 1
            End If
            VLV_PARAMETROS(XLL_CONTA, 3) = VFV_ITENS(XGI_INDICE, 3)
            VLV_PARAMETROS(XLL_CONTA, 4) = VFV_ITENS(XGI_INDICE, 6)
            VLV_PARAMETROS(XLL_CONTA, 5) = VFV_ITENS(XGI_INDICE, 8)
            VLV_PARAMETROS(XLL_CONTA, 9) = VFV_ITENS(XGI_INDICE, 7)
            VLV_PARAMETROS(XLL_CONTA, 10) = "I"  'Definir se entra
            VLV_PARAMETROS(XLL_CONTA, 11) = 0
            VLV_PARAMETROS(XLL_CONTA, 14) = VFV_ITENS(XGI_INDICE, 2)
            XLL_CONTA = XLL_CONTA + 1
        End If
    Next

    XLO_ITEM.Close
    Set XLO_ITEM = Nothing

'GRAVA CONTABILIZAÇÃO DA NOTA
    subContabilidade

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
Public Sub subAtualizaVlTotal()
    LblValorTotal.Caption = 0
    For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
        If VFV_ITENS(XGI_INDICE, 6) > 0 Then
            LblValorTotal.Caption = CDbl(LblValorTotal.Caption) + _
                                (VFV_ITENS(XGI_INDICE, 6) * VFV_ITENS(XGI_INDICE, 8))
            LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 2)
        End If
    Next
End Sub

Private Sub CmdItens_Click()
    If funChecarCampos Then Exit Sub

    Call subPreencherGRID
    CmdItens.Enabled = False
End Sub


Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub CmdSairItem_Click()
    GrdItens.Enabled = True
    PanAltUnidade.Visible = False
    PanPedido.Enabled = True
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
    If DtpDTMovimento.Value < XLD_DTCONSUMO Then
        MsgBox "A data de devolução não pode ser menor que a data do Consumo", vbCritical + vbOKOnly, "ATENÇÃO"
        DtpDTMovimento.Value = XLD_DTCONSUMO
        Exit Sub
    End If
    If XInserir = "A" Then
        GrdItens.SetFocus
        GrdItens.MoveFirst
        If GrdItens.Columns(0) = "" Then
            Exit Sub
        End If
        Do While Not GrdItens.EOF
            '===================================================================================================
            If GrdItens.Columns("Natureza") = "Consignado" Then
                XLF_QTDCONSIGNADO = GrdItens.Columns("Quantidade a devolver")
            ElseIf GrdItens.Columns("Natureza") = "Doado" Then
                XLF_QTDDOADO = GrdItens.Columns("Quantidade a devolver")
            Else
                XLF_QTDNORMAL = GrdItens.Columns("Quantidade a devolver")
            End If
            If funChecaSaldo("E", _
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
                GrdItens.Refresh
                GrdItens.MoveFirst
                Exit Sub
            End If
            GrdItens.MoveNext
        Loop
        GrdItens.MoveFirst
    End If
End Sub


Private Sub Form_Activate()
    Set Formulario = FrmDevConsumo
    Formulario.Top = 1000
    Formulario.Left = 0
    If XInserir = "I" Then
        FrmDevConsumo.Caption = FrmDevConsumo.Caption & " - Inclusão"
        subPrepararInsercao
        TxtNRequisicao.SetFocus
    ElseIf XInserir = "A" Then
        FrmDevConsumo.Caption = FrmDevConsumo.Caption & " - Alteração"
        SubPreencheCampos
    End If
End Sub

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
    Dim XLL_CATEGORIA       As Long
    
    'Só contabiliza se o tipo de contabilização for Base Provisão
    If XGT_TIPOEXPORTACAO <> "PC" Then
        Exit Sub
    End If
    
    'Já está sendo checado em funChecarCampos
    'XLB_PROVISIONA = funProvisiona("G")   'Gravar
    XLB_PROVISIONA = True
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        'DISTRIBUIÇÃO
        'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
        VLX_CONTCAT.ReDim 0, 0, 0, 2
        'SELECIONA O VALOR DO ITEM NA NOTA
        For XGI_INDICE = 0 To VFV_ITENS.UpperBound(1)
            XLF_VLITEM = (VFV_ITENS(XGI_INDICE, 6) * VFV_ITENS(XGI_INDICE, 8))
            
            If VFV_ITENS(XGI_INDICE, 6) > 0 Then
                XLT_CONTAESTOQUE = ""
                XLT_CONTAAPLICACAO = ""
                XGT_SQL = "SELECT * FROM Materiais WHERE mate_cd_reduzido = " & VFV_ITENS(XGI_INDICE, 7)
                SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
                XLL_CATEGORIA = XLO_CATEGORIA!cate_cd_categoria
                XLO_CATEGORIA.Close
                XLB_TESTA = funChecaCategoria(CStr(XLL_CATEGORIA), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
                If VLX_CONTCAT(0, 0) = Empty Then
                    VLX_CONTCAT(0, 0) = XLT_CONTAAPLICACAO
                    VLX_CONTCAT(0, 1) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(0, 2) = XLF_VLITEM
                Else
                    XLI_CATEGORIA = -1
                    For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                        If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) And _
                           XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 1) Then
                            XLI_CATEGORIA = XLI_X
                            Exit For
                        End If
                    Next
                    If XLI_CATEGORIA = -1 Then
                        VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                        XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                        VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
                        VLX_CONTCAT(XLI_CATEGORIA, 1) = XLT_CONTAESTOQUE
                        VLX_CONTCAT(XLI_CATEGORIA, 2) = 0
                    End If
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + XLF_VLITEM
                End If
            End If
        Next
        
'        'Pegar a Conta do Fornecedor
'        DatFornecedor.Recordset.Bookmark = CboFornecedor(0).SelectedItem
'        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
'        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'ED - Estoque Devolucao Consumo
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Chave) & " AND " & _
                          "lanc_tx_Origem = 'ED' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        'Consumo
        XLT_HISTORICO = "Devolução Consumo (" & TxtCCOrigem.Text & ") RM " & TxtNRequisicao.Text
        
        XLT_PCR = "'" & XFT_CCOrigem & "'"
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = ED - Estoque Devolução Consumo
        XLD_COMPETENCIA = DtpDTMovimento.Value
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'ED' AND " & _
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
        If VLX_CONTCAT(0, 0) <> Empty Then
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
                                VLX_CONTCAT(XLI_X, 1) & "'," & _
                                "Null" & ", '" & _
                                VLX_CONTCAT(XLI_X, 0) & "', " & _
                                XLT_PCR & ", " & _
                                FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & ", '" & _
                                XLT_HISTORICO & "', '" & _
                                "ED" & "'," & _
                                CStr(Chave) & _
                                ")"
                Conexao.Execute XLT_SQL
            Next
        End If
    End If
    '***********************************************

End Sub
Function funProvisiona() As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLT_MENS        As String
    
    XLB_PROVISIONA = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(DtpDTMovimento.Value) <> "A" Then
            XLT_MENS = "Não é possível efetivar consumo nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
        End If
    
    End If
    
    funProvisiona = XLB_PROVISIONA
End Function


Private Sub subPreencherGRID()
    Dim XLT_SQL As String
    Dim XLO_CHECK As adodb.Recordset
    Dim XLO_CHECKUN As adodb.Recordset
    Dim XLT_UNIDADECONTROLE As String
    Dim XLD_VALOR As Double
    Dim XLL_LINHA As Long
    
    XLT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE sama_nr_Requisicao = '" & _
        FunNulo(TxtNRequisicao.Text) & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
    
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        MsgBox "Requisição Não Cadastrada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        TxtNRequisicao.SetFocus
        Exit Sub
    End If
    
    XLT_SQL = "select * from ConsEstItensSaidaMateriais WHERE sama_nr_Ordem = '" & _
                XLO_CHECK!sama_nr_Ordem & "'"
    subCarregaVetor XLT_SQL, Array("CodReduzido", "mate_tx_NomeGenerico", "itsa_cd_NaturezaItem", "unfo_cd_UnidadeFornecimento", _
                                         "itsa_vl_QuantSaida", "", "", "mate_cd_reduzido", "itsa_vl_Unitario"), _
                    VFV_ITENS, GrdItens
    
    XLO_CHECK.Close
    Set XLO_CHECK = Nothing
    GrdItens.MoveFirst
    
    'Definir Quantidade já recebida
    Do While Not GrdItens.EOF
        XLL_LINHA = GrdItens.row
        If GrdItens.Columns("Quantidade Recebida") = "" Then   'Quantidade Recebida
            GrdItens.Columns("Quantidade Recebida") = 0
        End If
        
        'Fazer um SQL com SUM para pegar quantidade já devolvida
        'Partindo do pre-suposto que esta devolvendo sempre na unidade padrao de consumo
        XLT_SQL = "SELECT * FROM ConsESTItensDevolvidos " & _
                   "WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND " & _
                         "enma_nr_Requisicao = '" & TxtNRequisicao.Text & "' AND " & _
                         "iten_cd_NaturezaItem = '" & GrdItens.Columns("Natureza").Value & "'"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        XLD_VALOR = 0
        If Not XLO_CHECK.EOF Then
            'Já traz a quantidade já devolvida na Unidade de Controle
            XLD_VALOR = XLO_CHECK!TotQTD
            'Pegar a Unidade padrão para o item que será totalizado
            XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND unfo_bl_UnidadePadrao = 'S'"
            SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
            If Not XLO_CHECKUN.EOF Then
                XLT_UNIDADECONTROLE = XLO_CHECKUN!unfo_cd_UnidadeFornecimento
                XLO_CHECKUN.Close
                Set XLO_CHECKUN = Nothing
                
                'Checar se o grid esta com a unidade padrão, senão converter
                If GrdItens.Columns("Un.") <> XLT_UNIDADECONTROLE Then
                    XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND unfo_cd_unidadefornecimento = '" & GrdItens.Columns("Un.") & "'"
                    SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
                    GrdItens.Columns("Quantidade Recebida") = CSng(GrdItens.Columns("Quantidade Recebida")) * XLO_CHECKUN!unfo_vl_unidadepadrao
                    GrdItens.Columns("Valor Unitário") = CSng(GrdItens.Columns("Valor Unitário")) / XLO_CHECKUN!unfo_vl_unidadepadrao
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
        If XInserir = "A" Then
            'Prencher com dados gravados
            XLT_SQL = "SELECT * FROM ConsESTitensEntradaQTDpd " & _
                        "WHERE enma_nr_ordem = " & CStr(Chave) & " AND " & _
                              "mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido") & " AND " & _
                              "iten_cd_NaturezaItem = '" & GrdItens.Columns("Natureza").Value & "'"
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            If Not XLO_CHECK.EOF Then
                If GrdItens.Columns("Un.") <> XLT_UNIDADECONTROLE Then
                    GrdItens.Columns("Quantidade já devolvida") = CSng(GrdItens.Columns("Quantidade já devolvida")) - XLO_CHECK!TotQTDup
                    GrdItens.Columns("Quantidade a devolver") = XLO_CHECK!TotQTDup
                Else
                    GrdItens.Columns("Quantidade já devolvida") = CSng(GrdItens.Columns("Quantidade já devolvida")) - XLO_CHECK!QtdUNForn
                    GrdItens.Columns("Quantidade a devolver") = XLO_CHECK!QtdUNForn
                End If
            Else
                GrdItens.Columns("Quantidade a devolver") = 0
            End If
            XLO_CHECK.Close
            Set XLO_CHECK = Nothing
        End If
        
        GrdItens.MoveNext
    Loop
    GrdItens.Enabled = True
    GrdItens.ReBind
    GrdItens.MoveFirst
    GrdItens.SetFocus
End Sub
Private Sub subPreencherGRID_Vetor()
    Dim XLT_SQL As String
    Dim XLO_CHECK As adodb.Recordset
    Dim XLO_CHECKUN As adodb.Recordset
    Dim XLT_UNIDADECONTROLE As String
    Dim XLD_VALOR As Double
    Dim XLL_LINHA As Long
    
    XLT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE sama_nr_Requisicao = '" & _
        FunNulo(TxtNRequisicao.Text) & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
    
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        MsgBox "Requisição Não Cadastrada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        TxtNRequisicao.SetFocus
        Exit Sub
    End If
    
    XLT_SQL = "select * from ConsEstItensSaidaMateriais WHERE sama_nr_Ordem = '" & _
                XLO_CHECK!sama_nr_Ordem & "'"
    subCarregaVetor XLT_SQL, Array("CodReduzido", "mate_tx_NomeGenerico", "itsa_cd_NaturezaItem", "unfo_cd_UnidadeFornecimento", _
                                         "itsa_vl_QuantSaida", "", "", "mate_cd_reduzido", "itsa_vl_Unitario"), _
                    VFV_ITENS, GrdItens
    
    XLO_CHECK.Close
    Set XLO_CHECK = Nothing
    GrdItens.MoveFirst
    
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
    
    'Definir Quantidade já recebida
    For XLL_LINHA = 0 To VFV_ITENS.UpperBound(1)   'UBound(VFV_ITENS, 1)
        If VFV_ITENS(XLL_LINHA, 4) = Empty Then  'Quantidade Recebida
            VFV_ITENS(XLL_LINHA, 4) = 0
        End If
        
        'Fazer um SQL com SUM para pegar quantidade já devolvida
        XLT_SQL = "SELECT * FROM ConsESTItensDevolvidos WHERE mate_cd_Reduzido = " & VFV_ITENS(XLL_LINHA, 7) & " AND enma_nr_Requisicao = '" & TxtNRequisicao.Text & "'"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        XLD_VALOR = 0
        If Not XLO_CHECK.EOF Then
            'Já traz a quantidade já devolvida na Unidade de Controle
            XLD_VALOR = XLO_CHECK!TotQTD
            'Pegar a Unidade padrão para o item que será totalizado
            XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & VFV_ITENS(XLL_LINHA, 7) & " AND unfo_bl_UnidadePadrao = 'S'"
            SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
            If Not XLO_CHECKUN.EOF Then
                XLT_UNIDADECONTROLE = XLO_CHECKUN!unfo_cd_UnidadeFornecimento
                XLO_CHECKUN.Close
                Set XLO_CHECKUN = Nothing
                'Checar se o grid esta com a unidade padrão, senão converter
                If VFV_ITENS(XLL_LINHA, 3) <> XLT_UNIDADECONTROLE Then
                    XLT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & VFV_ITENS(XLL_LINHA, 7) & " AND unfo_cd_unidadefornecimento = '" & VFV_ITENS(XLL_LINHA, 3) & "'"
                    SubQOpenRecordset XLO_CHECKUN, XLT_SQL, Estatico
                    VFV_ITENS(XLL_LINHA, 4) = CSng(VFV_ITENS(XLL_LINHA, 4)) * XLO_CHECKUN!unfo_vl_unidadepadrao
                    VFV_ITENS(XLL_LINHA, 3) = XLT_UNIDADECONTROLE
                End If
            Else
                XLO_CHECKUN.Close
                Set XLO_CHECKUN = Nothing
                
            End If
        End If
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        VFV_ITENS(XLL_LINHA, 5) = XLD_VALOR
        
        'Na inserção de uma nota preenche a quantidade com o saldo
        'GrdItens.Columns("Quantidade a devolver") = CSng(GrdItens.Columns("Quantidade Recebida")) - CSng(GrdItens.Columns("Quantidade já devolvida"))
        VFV_ITENS(XLL_LINHA, 6) = CSng(VFV_ITENS(XLL_LINHA, 4)) - XLD_VALOR
        If XInserir = "A" Then
            'Prencher com dados gravados
            XLT_SQL = "SELECT * FROM ConsESTitensEntradaQTDpd WHERE enma_nr_ordem = " & Chave & " AND mate_cd_Reduzido = " & VFV_ITENS(XLL_LINHA, 7)
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
            If Not XLO_CHECK.EOF Then
                If VFV_ITENS(XLL_LINHA, 3) <> XLT_UNIDADECONTROLE Then
                    XLD_VALOR = XLO_CHECK!TotQTDup
                Else
                    XLD_VALOR = XLO_CHECK!QtdUNForn
                End If
                VFV_ITENS(XLL_LINHA, 5) = CSng(VFV_ITENS(XLL_LINHA, 5)) - XLD_VALOR
                VFV_ITENS(XLL_LINHA, 6) = XLD_VALOR
            Else
                VFV_ITENS(XLL_LINHA, 6) = 0
            End If
            XLO_CHECK.Close
            Set XLO_CHECK = Nothing
        End If
    Next
    GrdItens.Enabled = True
    GrdItens.ReBind
    GrdItens.MoveFirst
    GrdItens.SetFocus
End Sub


Private Sub Form_Load()
    Dim XLO_ULTENTRADA As adodb.Recordset
    Dim XLT_SQL As String
    'Ajustar a Tela à resolução do monitor
    FrmDevConsumo.Top = Int(Resolucaoy - FrmDevConsumo.Height) / 2
    FrmDevConsumo.Left = Int(ResolucaoX - FrmDevConsumo.Width) / 2
    
'PEGA ULTIMA ENTRADA PARA DEFINIR ROTINA DE CALCULO DO CUSTO MÉDIO
    XLT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
              XFT_CODALMOXARIFADO & "' AND enma_cd_NaturezaDocumento='" & _
              XGT_ESTOQUEENTRADA & "' ORDER BY enma_dt_Entrada DESC"
    SubQOpenRecordset XLO_ULTENTRADA, XLT_SQL, Estatico
    If Not XLO_ULTENTRADA.EOF Then
        XFD_ULTENTRADA = XLO_ULTENTRADA.Fields("enma_dt_Entrada")
    Else
        XFD_ULTENTRADA = Date
    End If
    XLO_ULTENTRADA.Close
    Set XLO_ULTENTRADA = Nothing
    
    
End Sub
Private Sub SubPreencheCampos()
    
'VARIAVEIS
    Dim XLT_CODMATERIAL As String
    Dim XLO_ENTRADA     As adodb.Recordset
    
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
    If Not XLO_ENTRADA.EOF Then
        TxtNRequisicao.Text = FunNulo(XLO_ENTRADA.Fields("enma_nr_Requisicao"))
        TxtNRequisicao.Enabled = False
        DtpDTMovimento.Value = FunNulo(XLO_ENTRADA.Fields("enma_dt_Entrada"))
'        DtpDTMovimento.Enabled = False
        'LblValorTotal.Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA.Fields("enma_vl_ValorMercadoria")), 2)
        
        Call TxtNRequisicao_LostFocus
        Call CmdItens_Click
    End If
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
    Screen.MousePointer = vbDefault
End Sub

Private Sub GrdItens_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 6 Then
        If Not IsNumeric(GrdItens.Columns(ColIndex)) Then
            MsgBox "O conteúdo de " & GrdItens.Columns(ColIndex).Caption & " deve ser numérico", vbCritical, "ATENÇÃO"
            Cancel = True
        Else
            If CSng(GrdItens.Columns(6)) > CSng(GrdItens.Columns(4)) - CSng(GrdItens.Columns(5)) Then
                MsgBox "O valor de " & GrdItens.Columns(ColIndex).Caption & " deve ser, no máximo, a diferença da quantidade recebida menos a quantidade já recebida", vbCritical, "ATENÇÃO"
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
    CmdItens.Enabled = True
End Sub

Private Sub TxtNRequisicao_LostFocus()
    Dim XLT_SQL As String
    Dim XLO_CHECK As adodb.Recordset
    
    XLT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE sama_nr_Requisicao = '" & _
        FunNulo(TxtNRequisicao.Text) & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
    
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
    If XLO_CHECK.EOF Then
        If TxtNRequisicao.Text <> "" Then
            MsgBox "Requisição Não Cadastrada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            TxtNRequisicao.SetFocus
        End If
    Else
        If XLO_CHECK!sama_tx_entregue = "N" Then
            MsgBox "Não pode haver devolução de uma RM que ainda não foi entregue.", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            TxtNRequisicao.SetFocus
        Else
            TxtCCOrigem.Text = XLO_CHECK!CrDescrDestino
            XFT_CCOrigem = XLO_CHECK!CrDestino
            XLD_DTCONSUMO = XLO_CHECK!sama_dt_Saida
        End If
    End If
    XLO_CHECK.Close
    Set XLO_CHECK = Nothing
    
End Sub


