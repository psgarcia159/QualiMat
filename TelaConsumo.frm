VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaConsumo 
   Caption         =   "Manutenção e Consulta de Consumos e Devoluções de Consumo"
   ClientHeight    =   4545
   ClientLeft      =   1500
   ClientTop       =   1455
   ClientWidth     =   8880
   Icon            =   "TelaConsumo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaConsumo.frx":08CA
      Height          =   2985
      Left            =   45
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5265
      _LayoutType     =   4
      _RowHeight      =   27
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data do Movimento"
      Columns(0).DataField=   "DtMovimento"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Nº da Requisição"
      Columns(1).DataField=   "NrRequisicao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Tipo do Movimento"
      Columns(2).DataField=   "TipoMovimento"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Aplic. Direta"
      Columns(3).DataField=   "Apl"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Ordem Compra"
      Columns(4).DataField=   "NumOrdem"
      Columns(4).NumberFormat=   "0000"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Centro Custo Origem"
      Columns(5).DataField=   "CrOrigemDescr"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Centro de Custo Destino"
      Columns(6).DataField=   "CrDestinoDescr"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Valor Total"
      Columns(7).DataField=   "VlTransferencia"
      Columns(7).NumberFormat=   "###,##0.#0"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Material Entregue"
      Columns(8).DataField=   "sama_tx_entregue"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Nº DOC"
      Columns(9).DataField=   "CodMovimento"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   10
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=10"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1879"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1799"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=1852"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1773"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=514"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=1852"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=1773"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=513"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(2)._MinWidth=78665500"
      Splits(0)._ColumnProps(21)=   "Column(3).Width=1191"
      Splits(0)._ColumnProps(22)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(3)._WidthInPix=1111"
      Splits(0)._ColumnProps(24)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._ColStyle=513"
      Splits(0)._ColumnProps(26)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(27)=   "Column(3)._MinWidth=78665500"
      Splits(0)._ColumnProps(28)=   "Column(4).Width=1349"
      Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=1270"
      Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(33)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(34)=   "Column(4)._MinWidth=78665500"
      Splits(0)._ColumnProps(35)=   "Column(5).Width=3942"
      Splits(0)._ColumnProps(36)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(5)._WidthInPix=3863"
      Splits(0)._ColumnProps(38)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._ColStyle=512"
      Splits(0)._ColumnProps(40)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(41)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(42)=   "Column(5)._MinWidth=-1"
      Splits(0)._ColumnProps(43)=   "Column(6).Width=3863"
      Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=3784"
      Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=516"
      Splits(0)._ColumnProps(48)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(50)=   "Column(7).Width=1958"
      Splits(0)._ColumnProps(51)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(7)._WidthInPix=1879"
      Splits(0)._ColumnProps(53)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(7)._ColStyle=514"
      Splits(0)._ColumnProps(55)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(56)=   "Column(8).Width=1588"
      Splits(0)._ColumnProps(57)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(58)=   "Column(8)._WidthInPix=1508"
      Splits(0)._ColumnProps(59)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(60)=   "Column(8)._ColStyle=513"
      Splits(0)._ColumnProps(61)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(62)=   "Column(8)._MinWidth=92062720"
      Splits(0)._ColumnProps(63)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(64)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(65)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(66)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(67)=   "Column(9)._ColStyle=516"
      Splits(0)._ColumnProps(68)=   "Column(9).Order=10"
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
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=102,.parent=87,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=99,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=100,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=101,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=24,.parent=87,.alignment=1"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=87,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=87,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=20,.parent=87,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=28,.parent=87,.alignment=0,.wraptext=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=54,.parent=87,.wraptext=-1"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=51,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=52,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=53,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=32,.parent=87,.alignment=1"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=16,.parent=87,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=13,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=14,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=15,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=58,.parent=87"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=91"
      _StyleDefs(72)  =   "Named:id=33:Normal"
      _StyleDefs(73)  =   ":id=33,.parent=0"
      _StyleDefs(74)  =   "Named:id=34:Heading"
      _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(76)  =   ":id=34,.wraptext=-1"
      _StyleDefs(77)  =   "Named:id=35:Footing"
      _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(79)  =   "Named:id=36:Selected"
      _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=37:Caption"
      _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(83)  =   "Named:id=38:HighlightRow"
      _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(85)  =   "Named:id=39:EvenRow"
      _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(87)  =   "Named:id=40:OddRow"
      _StyleDefs(88)  =   ":id=40,.parent=33"
      _StyleDefs(89)  =   "Named:id=41:RecordSelector"
      _StyleDefs(90)  =   ":id=41,.parent=34"
      _StyleDefs(91)  =   "Named:id=42:FilterBar"
      _StyleDefs(92)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   765
      Left            =   30
      TabIndex        =   13
      Top             =   3810
      Width           =   8910
      _Version        =   65536
      _ExtentX        =   15716
      _ExtentY        =   1349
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
      Begin VB.CommandButton CmdEntregaParcial 
         Caption         =   "En&trega Parcial"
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
         Left            =   5313
         TabIndex        =   6
         Top             =   30
         Width           =   1740
      End
      Begin VB.CommandButton CmdEntrega 
         Caption         =   "E&ntrega"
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
         Left            =   3547
         TabIndex        =   5
         Top             =   30
         Width           =   1740
      End
      Begin VB.CommandButton CmdConsumo 
         Caption         =   "&Consumo"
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
         Left            =   15
         TabIndex        =   3
         Top             =   30
         Width           =   1740
      End
      Begin VB.CommandButton CmdDevolucao 
         Caption         =   "&Devolução"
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
         Left            =   1781
         TabIndex        =   4
         Top             =   30
         Width           =   1740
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
         Left            =   7080
         TabIndex        =   7
         Top             =   30
         Width           =   1740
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
         Left            =   15
         TabIndex        =   8
         Top             =   390
         Width           =   1740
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
         Left            =   1781
         TabIndex        =   9
         Top             =   390
         Width           =   1740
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
         Left            =   3547
         TabIndex        =   10
         Top             =   390
         Width           =   1740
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
         Left            =   5313
         TabIndex        =   11
         Top             =   390
         Width           =   1740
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
         Left            =   7080
         TabIndex        =   12
         Top             =   390
         Width           =   1740
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   120
      Top             =   5880
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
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
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaConsumo.frx":08DF
      Height          =   315
      Left            =   2970
      TabIndex        =   1
      Top             =   3105
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DtMovimento"
      BoundColumn     =   "CodMovimento"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaConsumo.frx":08F4
      Height          =   315
      Left            =   2970
      TabIndex        =   2
      Top             =   3465
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cere_Tx_Descricao"
      BoundColumn     =   "cere_cd_Pcr"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   2520
      Top             =   5880
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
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
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1935
      TabIndex        =   15
      Top             =   3495
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Data do Movimento:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   780
      TabIndex        =   14
      Top             =   3165
      Width           =   2115
   End
End
Attribute VB_Name = "TelaConsumo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim errLoop As ADODB.Error
Dim StrError As String
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer          ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String           ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String       ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long             ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String         ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean      'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String          'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String           'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String          'Atualizar o SQL Ativo após modificações de filtro e ordem
Dim XFT_CODALMOXARIFADO As String   'CODIGO DO ALMOXARIFADO ATIVO

Private Sub subExcluirConsumo()
'    On Error GoTo TrataErro

'Variaveis
    Dim Houve_Erro As Integer
    Dim VLX_ITENS       As New XArray   'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLL_CODMATE     As Long
    Dim XLT_NATITEM     As String
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLO_CONSITSA    As ADODB.Recordset
    Dim XLO_EXCLUSAO    As ADODB.Recordset
    Dim XLO_EXISTE As Object

    Houve_Erro = False

    If Adodc1.Recordset!apl <> "Nao" Then
        MsgBox "Esta Saída é uma Aplicação Direta, Não pode ser Excluida", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    'Não permitir apagar consumo relacionado com RM (itens, pois a mesma pode ter sido cancelada)
    'Verificar existencia da RM e se ela não foi cancelada
    XGT_SQL = "SELECT * FROM RequisicoesMateriais " & _
               "WHERE rema_cd_Codigo = " & TDBGrid1.Columns("Nº da Requisição")
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
    If Not XLO_EXISTE.EOF Then
        If IsNull(XLO_EXISTE!rema_cd_cancelada) Or XLO_EXISTE!rema_cd_cancelada = "N" Then
            MsgBox "Este consumo não pode ser excluído, pois está relacionado com uma RM ativa.", vbCritical + vbOKOnly, "ATENÇÃO"
            TDBGrid1.SetFocus
            Exit Sub
        End If
    End If
    XLO_EXISTE.Close
    
    SubDesabilitaBotoes
    If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo + _
    vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then 'Confirma exclusão

        Screen.MousePointer = vbHourglass

'SELECIONA OS DADOS DO ITEM
       Conexao.BeginTrans
        XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & Adodc1.Recordset!CodMovimento.Value
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 14
        XGI_INDICE = -1
        Do While Not XLO_ITENS.EOF
            XGI_INDICE = XGI_INDICE + 1
            XLL_CODMATE = XLO_ITENS!mate_cd_Reduzido.Value
            XLT_NATITEM = XLO_ITENS!itsa_cd_NaturezaItem.Value
            VLX_ITENS(XGI_INDICE, 9) = XLL_CODMATE
            VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
'====================================================================================================================
'ATUALIZA SALDO DE CONSIGNACOES
'VERIFICA SE EXISTE CONSIGNAÇÃO
            XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                      XLO_ITENS!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                      XLO_ITENS!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                      XLO_ITENS!itsa_cd_Codigo.Value
            SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
            If Not XLO_CONSITSA.EOF Then
                XLO_CONSITSA.MoveFirst
'====================================================================================================================
'REFAZ SALDO DE CONSIGNACAO

                Do While Not XLO_CONSITSA.EOF
                ' Linha alterada em 20/05/08 - Patrícia. Foi adicionada a função funTransfVirgPontoVariant ao valor XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                    XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                    "cons_vl_QuantSaida - " & funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value) & _
                    " WHERE cons_nr_Ordem=" & XLO_CONSITSA!cons_nr_Ordem.Value
                    Conexao.Execute XGT_SQL
                    XLO_CONSITSA.MoveNext
                Loop
                XLO_CONSITSA.Close
'====================================================================================================================
'APAGA RELACAO CONSIGNACAO ITAM SAIDA
                XGT_SQL = "DELETE FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                      XLO_ITENS!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                      XLO_ITENS!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                      XLO_ITENS!itsa_cd_Codigo.Value
                Conexao.Execute XGT_SQL
            Else
                XLO_CONSITSA.Close
            End If
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
'====================================================================================================================
'APAGA ITENS RELACIONADOS A ENTRADA
       XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & Adodc1.Recordset!CodMovimento
       Conexao.Execute XGT_SQL
        
        'CONTABILIDADE
        XGT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Adodc1.Recordset!CodMovimento) & " AND " & _
                          "lanc_tx_Origem = 'EC' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XGT_SQL
       
       'APAGA ENTRADA
       XGT_SQL = "DELETE FROM EntradaMateriais WHERE sama_nr_Ordem =" & Adodc1.Recordset!CodMovimento
       Conexao.Execute XGT_SQL
       XGT_SQL = "DELETE FROM SaidaMateriais WHERE sama_nr_Ordem =" & Adodc1.Recordset!CodMovimento
       Conexao.Execute XGT_SQL
       SubSaldoCMTotal VLX_ITENS, False, Adodc1.Recordset.Fields("DtMovimento")
       
       Conexao.CommitTrans
       
       If Houve_Erro = False Then
          FRM_QUANTID = funOperacaoQuantid("-")
          subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       End If

       Screen.MousePointer = vbDefault
    End If
    SubHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    Exit Sub
TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Screen.MousePointer = vbDefault
End Sub

'Armazena valores globais do formulario
Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
End Sub
Private Sub CboAlmoxarifado_Change()
    If CboAlmoxarifado.Text <> "" Then
        Screen.MousePointer = vbHourglass
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_SQL = "SELECT * FROM ConsESTConsumo WHERE ((TipoMovimento = 'Consumo' AND CrOrigem='" & XFT_CODALMOXARIFADO & "') " & _
                    "OR (TipoMovimento = 'Devolução' AND CrDestino='" & XFT_CODALMOXARIFADO & "'))"
        
'        XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & XFT_CODALMOXARIFADO & "' "
'        TelaConsumo.Caption = "Manutenção e Consulta das Devoluções"
'        XGT_SQL = XGT_SQL & "AND enma_cd_NaturezaDocumento = '4'"
'        TDBGrid1.Columns(0).Caption = "Data da Devolução"
        xLocalDescricao = "Data do Movimento"
        lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
        subCarregaDadosNV Adodc1, "", "DtMovimento DESC", "", XGT_SQL
        SubHabilitaBotoes
        filtra_especial = True
        subTelaValoresGlobais "G"
        PRIMEIRAVEZ = True
        Screen.MousePointer = vbDefault
    End If
End Sub

Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdConsumo_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "2") Then Exit Sub
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    XGT_ESTOQUEENTRADA = ""
    XGT_ESTOQUESAIDA = "4"
'
    FrmSaidaMaterial.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
    FrmSaidaMaterial.Show 1

'    FrmSaidaNovo.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
'    FrmSaidaNovo.XFT_NOMEALMOXARIFADO = CboAlmoxarifado.Text
'    FrmSaidaNovo.Show 1
    
    Screen.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub

'Exclusão de regsitro
Private Sub subExcluirDevolucao()
'Variaveis
    Dim Houve_Erro      As Integer
    Dim VLX_ITENS       As New XArray   'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLL_CODMATE     As Long         'CODIGO DO MATERIAL
    Dim XLT_NATITEM     As String       'NATUREZA DO ITEM
    Dim XLF_SALDO       As Double       'SALDO DO MATERIAL
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLO_EXCLUSAO    As ADODB.Recordset

    Houve_Erro = False

    'verifica se a exclusão dos itens não irar provocar saldo negativo
    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem=" & Adodc1.Recordset.Fields("CodMovimento")
    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
    Do While Not XLO_ITENS.EOF
        XLL_CODMATE = XLO_ITENS.Fields("mate_cd_Reduzido")
        XLF_SALDO = FunConverteUnContrPadrao(XLL_CODMATE, XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento"), XLO_ITENS.Fields("iten_vl_QuantItem"))
        XLT_NATITEM = XLO_ITENS.Fields("iten_cd_NaturezaItem")
        If FunValSaldoCMMaterial(CboAlmoxarifado.BoundText, XLL_CODMATE, _
            4, Date) - XLF_SALDO < 0 Then
            MsgBox "Esta Entrada NÃO pode ser excluida, Já houve saída de Material desta Nota", vbCritical + vbApplicationModal, "ATENÇÃO"
            Exit Sub
        End If
        XLO_ITENS.MoveNext
    Loop
    XLO_ITENS.Close

    SubDesabilitaBotoes
    If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo + _
    vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then 'Confirma exclusão

        Screen.MousePointer = vbHourglass
'        On Error GoTo RotuloErro
        'SELECIONA OS DADOS DO ITEM
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & Adodc1.Recordset.Fields("CodMovimento").Value
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 14
        XGI_INDICE = -1
        Do While Not XLO_ITENS.EOF
            XGI_INDICE = XGI_INDICE + 1
            XLL_CODMATE = XLO_ITENS.Fields("mate_cd_Reduzido")
            XLT_NATITEM = XLO_ITENS.Fields("iten_cd_NaturezaItem")
            VLX_ITENS(XGI_INDICE, 9) = XLL_CODMATE
            VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close

       Conexao.BeginTrans
       'APAGA ITENS RELACIONADOS A ENTRADA
       XGT_SQL = "DELETE FROM ItensEntrada WHERE enma_nr_Ordem = " & Adodc1.Recordset.Fields("CodMovimento")
       Conexao.Execute XGT_SQL
        
        'CONTABILIDADE
        XGT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Adodc1.Recordset!CodMovimento) & " AND " & _
                          "lanc_tx_Origem = 'ED' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XGT_SQL
       'APAGA ENTRADA
       XGT_SQL = "DELETE FROM EntradaMateriais WHERE enma_nr_Ordem =" & Adodc1.Recordset.Fields("CodMovimento")
       Conexao.Execute XGT_SQL
       SubSaldoCMTotal VLX_ITENS, False, Adodc1.Recordset.Fields("DtMovimento")
       
       Conexao.CommitTrans
       
       If Houve_Erro = False Then
          FRM_QUANTID = funOperacaoQuantid("-")
          subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       End If

       Screen.MousePointer = vbDefault
    End If
    SubHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    Exit Sub
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Sub subExecutaBaixa()
    Dim XLO_ITENSRM As Object
        
    Chave = Adodc1.Recordset.Fields("CodMovimento")
    Conexao.BeginTrans
    XGT_SQL = "SELECT * FROM ItensRMSaidaMateriais WHERE sama_nr_ordem = " & CStr(Chave)
    SubQOpenRecordset XLO_ITENSRM, XGT_SQL, Estatico
    If Not XLO_ITENSRM.EOF Then
        XGT_SQL = "UPDATE ItensRMSaidaMateriais SET irsm_dt_Atendimento = " & FunNuloData(Date, NomeSgbd) & " WHERE sama_nr_ordem = " & CStr(Chave)
        Conexao.Execute XGT_SQL
        Call subChecaStatusRM(XLO_ITENSRM!itrm_cd_codigo)
    End If
    XLO_ITENSRM.Close
    XGT_SQL = "UPDATE SaidaMateriais SET sama_tx_entregue = 'S' WHERE sama_nr_ordem = " & CStr(Chave)
    Conexao.Execute XGT_SQL
    Conexao.CommitTrans
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
End Sub


Private Sub subContabilizaBAIXA()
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
    Dim XLO_CHECK           As Object
    Dim XLT_SQL             As String
    Dim XLF_VLNOTA          As Double
    Dim XLF_VLNOTAIPI       As Double
    Dim XLF_VLITEM          As Double
    Dim XLF_PCITEM          As Double
    Dim XLT_PCR             As String
    Dim XLO_ITENS   As ADODB.Recordset
    Dim XLL_CODSAIDA        As Long
    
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
        'PEGA OS ITENS DA RM
    'VARIAVEIS
        Dim XLT_CODMATERIAL As String
        Dim XLL_CODMATATUAL As Long
        Dim XLO_PESQUISA   As ADODB.Recordset
        
    'SELECIONA A SAIDA
        XLL_CODSAIDA = Adodc1.Recordset.Fields("CodMovimento")
        XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CODSAIDA) & _
                  " ORDER BY sama_nr_Ordem, mate_cd_Reduzido, itsa_cd_Codigo"
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        Do While Not XLO_ITENS.EOF
            XLF_VLITEM = (CDbl(FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)) * FunNuloVal(XLO_ITENS!itsa_vl_Unitario.Value))
            
            If FunNulo(XLO_ITENS!ITSA_DT_ENTREGA.Value) <> "" Then
                XLT_CONTAESTOQUE = ""
                XLT_CONTAAPLICACAO = ""
                XLB_TESTA = funChecaCategoria(XLO_ITENS!cate_cd_categoria.Value, XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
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
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
        
'        'Pegar a Conta do Fornecedor
'        DatFornecedor.Recordset.Bookmark = CboFornecedor(0).SelectedItem
'        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
'        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'EC - Estoque Consumo
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XLL_CODSAIDA) & " AND " & _
                          "lanc_tx_Origem = 'EC' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        'Consumo
        XLT_HISTORICO = "Consumo (" & TDBGrid1.Columns("Centro de Custo Destino") & ") RM " & TDBGrid1.Columns("Nº da Requisição")
        
        XLT_PCR = "'" & Adodc1.Recordset.Fields("CrDestino") & "'"
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EC - Estoque Consumo
        XLD_COMPETENCIA = TDBGrid1.Columns("Data do Movimento")
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EC' AND " & _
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
                            VLX_CONTCAT(XLI_X, 0) & "'," & _
                            XLT_PCR & ", '" & _
                            VLX_CONTCAT(XLI_X, 1) & "', " & _
                            "Null" & ", " & _
                            FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & ", '" & _
                            XLT_HISTORICO & "', '" & _
                            "EC" & "'," & _
                            CStr(XLL_CODSAIDA) & _
                            ")"
            Conexao.Execute XLT_SQL
        Next
        
    End If
    '***********************************************

End Sub

Private Sub CmdEntrega_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "5") Then Exit Sub
'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona() Then
            Exit Sub
        End If
    End If
    If MsgBox("Confirma Entrega dos materias desta RM ?", vbQuestion + vbYesNo + _
        vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then 'Confirma entrega
        
        Call subExecutaBaixa
        XGT_SQL = "UPDATE ItensSaida SET itsa_dt_Entrega = " & FunNuloData(Date, NomeSgbd) & _
                  " WHERE sama_nr_ordem = " & CStr(Chave) & " AND itsa_dt_Entrega is null"
        Conexao.Execute XGT_SQL
        Call subContabilizaBAIXA
    End If
End Sub


Function funProvisiona() As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLT_MENS        As String
    
    XLB_PROVISIONA = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(TDBGrid1.Columns("Data do Movimento")) <> "A" Then
            XLT_MENS = "Não é possível efetivar consumo nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
        End If
    
    End If
    
    funProvisiona = XLB_PROVISIONA
End Function

Private Sub CmdEntregaParcial_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "5") Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("CodMovimento")
    XInserir = "B"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    XGT_ESTOQUEENTRADA = ""
    XGT_ESTOQUESAIDA = "4"
    FrmSaidaMaterial.XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
    FrmSaidaMaterial.Show 1
    
    Dim XLO_ITENSRM As Object
    Dim XLL_ITRM As Long
        
    Conexao.BeginTrans
    'Dar baixa nos itens da RM que foram entregues
    XGT_SQL = "SELECT * FROM ItensRMSaidaMateriais WHERE sama_nr_ordem = " & CStr(Chave)
    SubQOpenRecordset XLO_ITENSRM, XGT_SQL, Estatico
    If Not XLO_ITENSRM.EOF Then
        XLL_ITRM = XLO_ITENSRM!itrm_cd_codigo
        XLO_ITENSRM.Close
        XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_ordem = " & CStr(Chave)
        SubQOpenRecordset XLO_ITENSRM, XGT_SQL, Estatico
        Do While Not XLO_ITENSRM.EOF
            'Ele está dando baixa do item na RM, mesmo que haja alterado o consumo para valor
            'menor e não atenda completamente o item da RM
            If IsDate(XLO_ITENSRM!ITSA_DT_ENTREGA) Then
                XGT_SQL = "UPDATE ItensRMSaidaMateriais SET irsm_dt_Atendimento = " & FunNuloData(XLO_ITENSRM!ITSA_DT_ENTREGA, NomeSgbd) & _
                          " WHERE sama_nr_ordem = " & CStr(Chave) & " AND " & _
                          "       mate_cd_reduzido = " & CStr(XLO_ITENSRM!mate_cd_Reduzido)
            Else
                XGT_SQL = "UPDATE ItensRMSaidaMateriais SET irsm_dt_Atendimento = Null" & _
                          " WHERE sama_nr_ordem = " & CStr(Chave) & " AND " & _
                          "       mate_cd_reduzido = " & CStr(XLO_ITENSRM!mate_cd_Reduzido)
            End If
            Conexao.Execute XGT_SQL
            XLO_ITENSRM.MoveNext
        Loop
        Call subChecaStatusRM(XLL_ITRM)
    End If
    XLO_ITENSRM.Close
'    XGT_SQL = "UPDATE SaidaMateriais SET sama_tx_entregue = 'S' WHERE sama_nr_ordem = " & CStr(Chave)
'    Conexao.Execute XGT_SQL
    Conexao.CommitTrans
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub CmdExcluir_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "4") Then Exit Sub

   '***************CONTABILIDADE*******************
   'verificar se possui módulo de contabilidade e  exporta base provisão
    If XGT_TIPOEXPORTACAO = "PC" Then
        If funMesFechado(TDBGrid1.Columns("Data do Movimento")) <> "A" Then
            MsgBox "Não é possível excluir a Nota selecionada, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
   '***********************************************
    If Adodc1.Recordset.Fields("TipoMovimento") = "Consumo" Then
        Call subExcluirConsumo
    Else
        Call subExcluirDevolucao
    End If
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem das Devoluções de Centro de Custo")
    SubHabilitaBotoes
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
    SubDesabilitaBotoes
    cmdSelecao.Enabled = False
    Set Formulario = TelaConsumo
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"
    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If
    SubHabilitaBotoes
    TDBGrid1.SetFocus
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
'    'seleciona os almoxarifados da empresa
'    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
'              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_bl_AlmoxCentral DESC"
'    subconectarcontroledadosNV DatAlmoxarifado, XGT_SQL, Estatico
'    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
'        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
'        If Me.Visible Then
'            Unload Me
'            Exit Sub
'        Else
'            Exit Sub
'        End If
'    End If
'    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
'    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
'    XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
'    CboAlmoxarifado.BoundText = XFT_CODALMOXARIFADO
    Set Formulario = TelaConsumo
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaConsumo
    
    SubAjustaTelaLocQualiEst
    
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFT_CODALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFT_CODALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If

    'carrega grid
    subManutencaoJanelasAtivas "I", "TelaConsumo"
    CboAlmoxarifado.BoundText = XFT_CODALMOXARIFADO
'    subContaReg Adodc1
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaConsumo"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdConsumo.Enabled = True
    CmdDevolucao.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       cmdSelecao.Enabled = False
    Else
       cmdSelecao.Enabled = True
    End If
    If FunNuloVal(TDBGrid1.Columns("Material Entregue")) = "N" And TDBGrid1.Columns("Tipo do Movimento") = "Consumo" Then
        CmdEntrega.Enabled = True
        CmdEntregaParcial.Enabled = True
    Else
        CmdEntrega.Enabled = False
        CmdEntregaParcial.Enabled = False
    End If
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    SubDesabilitaBotoes
    Set Formulario = TelaConsumo
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    SubHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub
'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa inserção de registros
Private Sub CmdDevolucao_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "2") Then Exit Sub
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmDevConsumo.XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr")
'    FrmEntrDevolucao.Show 1
    FrmDevConsumo.Show 1
    Screen.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdConsumo.Enabled = False
    CmdDevolucao.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdEntrega.Enabled = False
    CmdEntregaParcial.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "3") Then Exit Sub
    
    Chave = Adodc1.Recordset.Fields("CodMovimento")
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    XGT_ESTOQUEENTRADA = ""
    XGT_ESTOQUESAIDA = "4"
    
    
    
    If Adodc1.Recordset.Fields("TipoMovimento") = "Consumo" Then
        FrmSaidaMaterial.XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        FrmSaidaMaterial.Show 1
        
'        FrmSaidaNovo.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
'        FrmSaidaNovo.XFT_NOMEALMOXARIFADO = CboAlmoxarifado.Text
'        FrmSaidaNovo.Show 1
    Else
        FrmDevConsumo.XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        FrmDevConsumo.Show 1
    End If
    Screen.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
    
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Material Entregue").CellValue(Bookmark) = "N" Then
        RowStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     cboLocalizar.BoundText = ""
     If Button = 2 And CmdDevolucao.Caption = "&Devolução" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaConsumo
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub


Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If FunNuloVal(TDBGrid1.Columns("Material Entregue")) = "N" And TDBGrid1.Columns("Tipo do Movimento") = "Consumo" Then
        CmdEntrega.Enabled = True
        CmdEntregaParcial.Enabled = True
    Else
        CmdEntrega.Enabled = False
        CmdEntregaParcial.Enabled = False
    End If
End Sub


