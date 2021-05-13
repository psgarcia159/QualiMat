VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaTransferencia 
   Caption         =   "Manutenção e Consulta das Transferências"
   ClientHeight    =   4545
   ClientLeft      =   1650
   ClientTop       =   4170
   ClientWidth     =   8880
   Icon            =   "TelaTransferencia.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaTransferencia.frx":08CA
      Height          =   3075
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5424
      _LayoutType     =   4
      _RowHeight      =   38
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data"
      Columns(0).DataField=   "DtMovimento"
      Columns(0).NumberFormat=   "dd/MM/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "N.º Requisição"
      Columns(1).DataField=   "NrRequisicao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Tipo Mov."
      Columns(2).DataField=   "TipoMovimento"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Aplicação Direta"
      Columns(3).DataField=   "Apl"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Nº Ordem Compra"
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
      Columns(6).Caption=   "Centro Custo Destino"
      Columns(6).DataField=   "CrDestinoDescr"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Valor Transferência"
      Columns(7).DataField=   "VlTransferencia"
      Columns(7).NumberFormat=   "###,##0.#0"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Apl"
      Columns(8).DataField=   "Apl"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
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
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1879"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1799"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=2011"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1931"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=516"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(1)._MinWidth=77205704"
      Splits(0)._ColumnProps(16)=   "Column(2).Width=926"
      Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=847"
      Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=513"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(2)._MinWidth=77707680"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=1720"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=1640"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=513"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(3)._MinWidth=77707680"
      Splits(0)._ColumnProps(30)=   "Column(4).Width=1667"
      Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=1588"
      Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(4)._MinWidth=77707680"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=4366"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=4286"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=516"
      Splits(0)._ColumnProps(42)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(44)=   "Column(5)._MinWidth=77707680"
      Splits(0)._ColumnProps(45)=   "Column(6).Width=4604"
      Splits(0)._ColumnProps(46)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._WidthInPix=4524"
      Splits(0)._ColumnProps(48)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(49)=   "Column(6)._ColStyle=516"
      Splits(0)._ColumnProps(50)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(51)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(52)=   "Column(6)._MinWidth=77687760"
      Splits(0)._ColumnProps(53)=   "Column(7).Width=2275"
      Splits(0)._ColumnProps(54)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(7)._WidthInPix=2196"
      Splits(0)._ColumnProps(56)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(57)=   "Column(7)._ColStyle=514"
      Splits(0)._ColumnProps(58)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(59)=   "Column(7)._MinWidth=77687760"
      Splits(0)._ColumnProps(60)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(61)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(63)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(8).AllowSizing=0"
      Splits(0)._ColumnProps(65)=   "Column(8)._ColStyle=516"
      Splits(0)._ColumnProps(66)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(67)=   "Column(8).FetchStyle=1"
      Splits(0)._ColumnProps(68)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(69)=   "Column(8).Order=9"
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
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=46,.parent=87,.alignment=3,.wraptext=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=43,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=44,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=45,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=24,.parent=87,.alignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=21,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=22,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=23,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=16,.parent=87,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=87,.wraptext=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=20,.parent=87,.wraptext=-1"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=62,.parent=87,.alignment=1,.wraptext=0"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=66,.parent=87"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=63,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=64,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=65,.parent=91"
      _StyleDefs(68)  =   "Named:id=33:Normal"
      _StyleDefs(69)  =   ":id=33,.parent=0"
      _StyleDefs(70)  =   "Named:id=34:Heading"
      _StyleDefs(71)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(72)  =   ":id=34,.wraptext=-1"
      _StyleDefs(73)  =   "Named:id=35:Footing"
      _StyleDefs(74)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(75)  =   "Named:id=36:Selected"
      _StyleDefs(76)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=37:Caption"
      _StyleDefs(78)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(79)  =   "Named:id=38:HighlightRow"
      _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=39:EvenRow"
      _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(83)  =   "Named:id=40:OddRow"
      _StyleDefs(84)  =   ":id=40,.parent=33"
      _StyleDefs(85)  =   "Named:id=41:RecordSelector"
      _StyleDefs(86)  =   ":id=41,.parent=34"
      _StyleDefs(87)  =   "Named:id=42:FilterBar"
      _StyleDefs(88)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   45
      TabIndex        =   12
      Top             =   4080
      Width           =   8835
      _Version        =   65536
      _ExtentX        =   15584
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdTransferencia 
         Caption         =   "&Transferência"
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
         Left            =   1837
         TabIndex        =   5
         Top             =   30
         Width           =   1335
      End
      Begin VB.CommandButton CmdInsSaida 
         Caption         =   "S&aída"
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
         Left            =   926
         TabIndex        =   4
         Top             =   30
         Width           =   870
      End
      Begin VB.CommandButton CmdInserir 
         Caption         =   "&Entrada"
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
         Width           =   870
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
         Left            =   3213
         TabIndex        =   6
         Top             =   30
         Width           =   870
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
         Left            =   4124
         TabIndex        =   7
         Top             =   30
         Width           =   870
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
         Left            =   5035
         TabIndex        =   8
         Top             =   30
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
         Left            =   6096
         TabIndex        =   9
         Top             =   30
         Width           =   870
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
         Left            =   7007
         TabIndex        =   10
         Top             =   30
         Width           =   870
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
         Left            =   7920
         TabIndex        =   11
         Top             =   30
         Width           =   870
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
      Bindings        =   "TelaTransferencia.frx":08DF
      Height          =   315
      Left            =   2655
      TabIndex        =   1
      Top             =   3240
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DtMovimento"
      BoundColumn     =   "CodEntrada"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaTransferencia.frx":08F4
      Height          =   315
      Left            =   2655
      TabIndex        =   2
      Top             =   3600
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
      Width           =   2550
      _ExtentX        =   4498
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
      Caption         =   "DatAlmoxarifado"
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
   Begin VB.Label LblLegenda 
      Alignment       =   2  'Center
      Caption         =   "Aplicação Direta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   600
      Left            =   7875
      TabIndex        =   15
      Top             =   3270
      Width           =   945
   End
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1620
      TabIndex        =   14
      Top             =   3660
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Data de Transferência:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   255
      TabIndex        =   13
      Top             =   3300
      Width           =   2310
   End
End
Attribute VB_Name = "TelaTransferencia"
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
Dim XFT_ALMOXARIFADO As String      'CODIGO DO ALMOXARIFADO ATIVO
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
        XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
'        If XGT_ESTOQUEENTRADA = 5 And XGT_ESTOQUESAIDA = 0 Then
'        'entrada
'            XGT_SQL = "SELECT * FROM ConsEstTransEntrada WHERE CrDestino='" & XFT_ALMOXARIFADO & "'"
'            TelaTransferencia.Caption = "Manutenção e Consulta das Transferência - Entrada"
'            TDBGrid1.Columns(2).Caption = "Centro de Custo Origem"
'            TDBGrid1.Columns(2).DataField = "CrOrigemDescr"
'            cboLocalizar.BoundColumn = "CodEntrada"
'        Else
'        'saida
'            XGT_SQL = "SELECT * FROM ConsEstTransSaida WHERE CrOrigem='" & XFT_ALMOXARIFADO & "'"
'            TelaTransferencia.Caption = "Manutenção e Consulta das Transferência - Saída"
'            TDBGrid1.Columns(2).Caption = "Centro de Custo Destino"
'            TDBGrid1.Columns(2).DataField = "CrDestinoDescr"
'            cboLocalizar.BoundColumn = "CodSaida"
'        End If
        'Nova chamada da consulta com UNION
        XGT_SQL = "SELECT * FROM ConsEstTransferencias WHERE (TipoMovimento = 'S' AND CrOrigem='" & _
            XFT_ALMOXARIFADO & "') OR (TipoMovimento = 'E' AND CrDestino='" & XFT_ALMOXARIFADO & "')"
        TelaTransferencia.Caption = "Manutenção e Consulta das Transferência"
        cboLocalizar.BoundColumn = "CodMovimento"
        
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

'Exclusão de regsitro
Private Sub CmdExcluir_Click()
    
'Variaveis
    Dim Houve_Erro      As Integer
    Dim XLO_ITENS       As ADODB.Recordset  'QUERY DOS ITENS
    Dim XLL_CODMATE     As Long             'CODIGO DO MATERIAL
    Dim XLF_SALDO       As Double           'SALDO DO MATERIAL
    Dim XLT_NATITEM     As String           'NATUREZA DO ITEM
    Dim XLT_CODALMOX    As String           'CODIGO DO ALMOXARIFADO
    Dim VLX_ITENS       As New XArray       'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLB_APAGAENTRADA As Boolean
    Dim XLB_APAGASAIDA As Boolean
    Dim XLI_NATITEM As Integer
    Dim XLL_CHAVE  As Long
    

    Houve_Erro = False
    XLB_APAGAENTRADA = False
    XLB_APAGASAIDA = False

'SELECIONA OS DADOS DO ITEM
    If Not IsNull(Adodc1.Recordset.Fields("CodEntrada").Value) Then
        XLB_APAGAENTRADA = True
        XLT_CODALMOX = Adodc1.Recordset.Fields("CrDestino").Value
        XLL_CHAVE = Adodc1.Recordset.Fields("CodEntrada").Value
    End If
    If Not IsNull(Adodc1.Recordset.Fields("CodSaida").Value) Then
        XLB_APAGASAIDA = True
    End If
    
    'Prepara vetor para cálculo de Custo Médio
    If XLB_APAGAENTRADA Then
    'SELECIONA OS DADOS DO ITEM
        XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & _
        Adodc1.Recordset.Fields("CodEntrada").Value
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 15
        XGI_INDICE = -1
        Do While Not XLO_ITENS.EOF
            XGI_INDICE = XGI_INDICE + 1
            VLX_ITENS(XGI_INDICE, 0) = Format(XLO_ITENS!mate_cd_Reduzido, "00000") & "-" _
                                       & XLO_ITENS!mate_nr_Digito
            VLX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!mate_tx_NomeGenerico.Value)
            VLX_ITENS(XGI_INDICE, 3) = XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value
            VLX_ITENS(XGI_INDICE, 9) = XLO_ITENS.Fields("mate_cd_Reduzido").Value
            VLX_ITENS(XGI_INDICE, 4) = FunConverteUnContrPadrao(VLX_ITENS(XGI_INDICE, 9), _
                VLX_ITENS(XGI_INDICE, 3), XLO_ITENS.Fields("iten_vl_QuantItem"))
            VLX_ITENS(XGI_INDICE, 14) = XLO_ITENS.Fields("iten_cd_NaturezaItem").Value
            VLX_ITENS(XGI_INDICE, 15) = XLO_ITENS.Fields("iten_tx_ListaAf").Value
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
    
    'VERIFICA SE A EXCLUSÃO DOS ITENS NÃO IRAR PROVOCAR SALDO NEGATIVO
        Dim XLF_QTDNORMAL     As Double
        Dim XLF_QTDDOADO      As Double
        Dim XLF_QTDCONSIGNADO As Double
        For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
            XLF_QTDNORMAL = 0
            XLF_QTDDOADO = 0
            XLF_QTDCONSIGNADO = 0
            Select Case VLX_ITENS(XGI_INDICE, 14)
                Case "N"
                    XLF_QTDNORMAL = VLX_ITENS(XGI_INDICE, 4)
                Case "D"
                    XLF_QTDDOADO = VLX_ITENS(XGI_INDICE, 4)
                Case "C"
                    XLF_QTDCONSIGNADO = VLX_ITENS(XGI_INDICE, 4)
            End Select
            If funChecaSaldo("*E", _
                             TDBGrid1.Columns("Data"), _
                             TDBGrid1.Columns("Data"), _
                             XLT_CODALMOX, _
                             XLL_CHAVE, _
                             VLX_ITENS(XGI_INDICE, 0), _
                             VLX_ITENS(XGI_INDICE, 1), _
                             VLX_ITENS(XGI_INDICE, 3), _
                             VLX_ITENS(XGI_INDICE, 9), _
                             XLF_QTDNORMAL, _
                             XLF_QTDDOADO, _
                             XLF_QTDCONSIGNADO) Then
                Exit Sub
            End If
        Next
    Else
        XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & _
        Adodc1.Recordset.Fields("CodSaida").Value
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 15
        XGI_INDICE = -1
        Do While Not XLO_ITENS.EOF
            XGI_INDICE = XGI_INDICE + 1
            VLX_ITENS(XGI_INDICE, 0) = Format(XLO_ITENS!mate_cd_Reduzido, "00000") & "-" _
                                       & XLO_ITENS!mate_nr_Digito
            VLX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!mate_tx_NomeGenerico.Value)
            VLX_ITENS(XGI_INDICE, 3) = XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value
            VLX_ITENS(XGI_INDICE, 9) = XLO_ITENS.Fields("mate_cd_Reduzido").Value
            VLX_ITENS(XGI_INDICE, 4) = FunConverteUnContrPadrao(VLX_ITENS(XGI_INDICE, 9), _
                VLX_ITENS(XGI_INDICE, 3), XLO_ITENS.Fields("itsa_vl_QuantSaida"))
            VLX_ITENS(XGI_INDICE, 14) = XLO_ITENS.Fields("itsa_cd_NaturezaItem").Value
            'VLX_ITENS(XGI_INDICE, 15) = XLO_ITENS.Fields("iten_tx_ListaAf").Value
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
    End If
    
    'Confirma exclusão
    If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo + _
        vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then

        Screen.MousePointer = vbHourglass
'        On Error GoTo RotuloErro
       Conexao.BeginTrans

       'APAGA ITENS RELACIONADOS A ENTRADA
       'APAGA OS ITENS DE SAIDA
       If XLB_APAGASAIDA Then
            XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & Adodc1.Recordset!CodSaida
            Conexao.Execute XGT_SQL
           'APAGA A SAIDA
            XGT_SQL = "DELETE FROM SaidaMateriais WHERE sama_nr_Ordem = " & Adodc1.Recordset!CodSaida
            Conexao.Execute XGT_SQL
       End If
       If XLB_APAGAENTRADA Then
            XGT_SQL = "DELETE FROM ItensEntrada WHERE enma_nr_Ordem = " & Adodc1.Recordset!codEntrada
            Conexao.Execute XGT_SQL
            XGT_SQL = "DELETE FROM CondicoesPagamentoEntrada WHERE enma_nr_Ordem = " & Adodc1.Recordset!codEntrada
            Conexao.Execute XGT_SQL
            'APAGA ENTRADA
            XGT_SQL = "DELETE FROM EntradaMateriais WHERE enma_nr_Ordem =" & Adodc1.Recordset!codEntrada
            Conexao.Execute XGT_SQL
       End If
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
'impressão da listagem
Private Sub CmdImprimir_Click()
    SubDesabilitaBotoes
    Select Case XGT_ESTOQUEENTRADA
        Case "0"
            Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem do Ajuste de Inventário")
        Case "4"
            Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem das Devoluções de Centro de Custo")
        Case "5"
            Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem das Transferências")
    End Select
    SubHabilitaBotoes
End Sub

Private Sub CmdInsSaida_Click()
    XGT_ESTOQUEENTRADA = "0"
    XGT_ESTOQUESAIDA = "1"
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmTransferencia.XFT_TIPOTRANSF = "S"
    FrmTransferencia.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
    FrmTransferencia.Show 1
    Screen.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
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
    Set Formulario = TelaTransferencia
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

Private Sub CmdTransferencia_Click()
    XGT_ESTOQUEENTRADA = "0"
    XGT_ESTOQUESAIDA = "1"
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmTransferencia.XFT_TIPOTRANSF = "T"
    FrmTransferencia.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
    FrmTransferencia.Show 1
    Screen.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFT_ALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFT_ALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    Set Formulario = TelaTransferencia
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaTransferencia
    
    SubAjustaTelaLocQualiEst
    LblLegenda.Top = CboAlmoxarifado.Top - 200
    
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_bl_AlmoxCentral DESC"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")

    cboLocalizar.BoundColumn = "CodMovimento"
    
    'carrega grid
    subManutencaoJanelasAtivas "I", "TelaTransferencia"
    CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    subContaReg Adodc1
    CmdInserir.Visible = False '04/12/09
    CmdInsSaida.Visible = False '04/12/09
    
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaTransferencia"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdInserir.Enabled = True
    CmdInsSaida.Enabled = True
    CmdTransferencia.Enabled = True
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
'    If XGT_ESTOQUEENTRADA = "0" Then
'        CmdInserir.Enabled = False
'        CmdExcluir.Enabled = False
'    End If
    CmdSair.Enabled = True
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       cmdSelecao.Enabled = False
    Else
       cmdSelecao.Enabled = True
    End If
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    SubDesabilitaBotoes
    Set Formulario = TelaTransferencia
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

Private Sub LblLegenda_Click()

End Sub

'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa inserção de registros
Private Sub CmdInserir_Click()
    XGT_ESTOQUEENTRADA = "5"
    XGT_ESTOQUESAIDA = "0"
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmTransferencia.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText  'DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr")
    FrmTransferencia.XFT_TIPOTRANSF = "E"
    FrmTransferencia.Show 1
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
    CmdInserir.Enabled = False
    CmdInsSaida.Enabled = False
    CmdTransferencia.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    If Adodc1.Recordset.Fields("TipoMovimento") = "E" Then
        FrmTransferencia.XFT_TIPOTRANSF = "E"
        XGT_ESTOQUEENTRADA = 5
        XGT_ESTOQUESAIDA = 0
    Else
        FrmTransferencia.XFT_TIPOTRANSF = "S"
        XGT_ESTOQUEENTRADA = "0"
        XGT_ESTOQUESAIDA = "1"
    End If
    Chave = Adodc1.Recordset.Fields("CodMovimento")
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmTransferencia.XFT_CODALMOXARIFADO = CboAlmoxarifado.BoundText
    FrmTransferencia.Show 1
    Screen.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Apl").CellValue(Bookmark) = "Sim" Then
        RowStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.BoundText = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaTransferencia
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub
