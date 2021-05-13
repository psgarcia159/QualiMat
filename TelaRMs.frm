VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaRMs 
   Caption         =   "Manutenção e Consulta de Requisições de Materiais (RM)"
   ClientHeight    =   4545
   ClientLeft      =   2355
   ClientTop       =   3330
   ClientWidth     =   8880
   Icon            =   "TelaRMs.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaRMs.frx":08CA
      Height          =   3225
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5689
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Nº da Requisição de Material"
      Columns(0).DataField=   "rema_cd_Codigo"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Data da Solicitação"
      Columns(1).DataField=   "rema_dt_Solicitacao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Solicitante"
      Columns(2).DataField=   "Solicitante"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Centro de Custo"
      Columns(3).DataField=   "PCRDestino"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Data de fechamento"
      Columns(4).DataField=   "rema_dt_fechamento"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Cancelado"
      Columns(5).DataField=   "rema_cd_cancelada"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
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
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=3175"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=3096"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=514"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=2487"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=2408"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=513"
      Splits(0)._ColumnProps(12)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(13)=   "Column(1)._MinWidth=16"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=5900"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=5821"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=512"
      Splits(0)._ColumnProps(19)=   "Column(2).FetchStyle=1"
      Splits(0)._ColumnProps(20)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(21)=   "Column(2)._MinWidth=77205704"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=5477"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=5398"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=512"
      Splits(0)._ColumnProps(27)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(28)=   "Column(3)._MinWidth=77205704"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=2434"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=2355"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(34)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(35)=   "Column(4)._MinWidth=78665500"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=516"
      Splits(0)._ColumnProps(41)=   "Column(5).Visible=0"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(5)._MinWidth=78665500"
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
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=24,.parent=87,.alignment=1"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=102,.parent=87,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=99,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=100,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=101,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=50,.parent=87,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=16,.parent=87,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=32,.parent=87"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=91"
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
      _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(69)  =   "Named:id=39:EvenRow"
      _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(71)  =   "Named:id=40:OddRow"
      _StyleDefs(72)  =   ":id=40,.parent=33"
      _StyleDefs(73)  =   "Named:id=41:RecordSelector"
      _StyleDefs(74)  =   ":id=41,.parent=34"
      _StyleDefs(75)  =   "Named:id=42:FilterBar"
      _StyleDefs(76)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   390
      Left            =   15
      TabIndex        =   13
      Top             =   4125
      Width           =   8865
      _Version        =   65536
      _ExtentX        =   15637
      _ExtentY        =   688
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
      Begin VB.CommandButton CmdFormulario 
         Caption         =   "&Formulário"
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
         Left            =   7063
         TabIndex        =   11
         Top             =   0
         Width           =   1035
      End
      Begin VB.CommandButton CmdCancela 
         Caption         =   "&Cancela RM"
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
         Left            =   2283
         TabIndex        =   6
         Top             =   0
         Width           =   1200
      End
      Begin VB.CommandButton CmdSituacao 
         Caption         =   "&Situação"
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
         Left            =   3509
         TabIndex        =   7
         Top             =   0
         Width           =   915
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
         Height          =   315
         Left            =   15
         TabIndex        =   3
         Top             =   0
         Width           =   720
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
         Height          =   315
         Left            =   761
         TabIndex        =   4
         Top             =   0
         Width           =   735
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
         Height          =   315
         Left            =   1522
         TabIndex        =   5
         Top             =   0
         Width           =   735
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
         Height          =   315
         Left            =   4450
         TabIndex        =   8
         Top             =   0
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
         Height          =   315
         Left            =   5421
         TabIndex        =   9
         Top             =   0
         Width           =   750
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
         Height          =   315
         Left            =   6197
         TabIndex        =   10
         Top             =   0
         Width           =   840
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
         Height          =   315
         Left            =   8130
         TabIndex        =   12
         Top             =   0
         Width           =   720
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
      Bindings        =   "TelaRMs.frx":08DF
      Height          =   315
      Left            =   2625
      TabIndex        =   1
      Top             =   3360
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "rema_cd_codigo"
      BoundColumn     =   "rema_cd_codigo"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaRMs.frx":08F4
      Height          =   315
      Left            =   2625
      TabIndex        =   2
      Top             =   3720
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
      Caption         =   "RM Cancelada"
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
      Left            =   7860
      TabIndex        =   16
      Top             =   3450
      Width           =   945
   End
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1530
      TabIndex        =   15
      Top             =   3780
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Requisição de Material:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   150
      TabIndex        =   14
      Top             =   3420
      Width           =   2340
   End
End
Attribute VB_Name = "TelaRMs"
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
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Dim XFL_ALMOXARIFADO As Long        'CODIGO DO ALMOXARIFADO ATIVO
Function funChecaExclusao(XLT_MENSOPT As String) As Boolean
'Variaveis
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLB_STATUS1     As Boolean      'Variavel que define Status do item
    Dim XLB_STATUS2     As Boolean      'Variavel que define Status do item
    Dim XLB_STATUS3     As Boolean      'Variavel que define Status do item
    Dim XLT_MENSAGEM    As String       'Composição da mensagem
    
    'Verificar se a RM já foi atendida em algum item
    XGT_SQL = "SELECT * FROM ConsESTItensRM WHERE rema_cd_codigo = " & CStr(Adodc1.Recordset.Fields("rema_cd_codigo").Value) & _
              " ORDER BY rema_cd_codigo, mate_cd_Reduzido"
    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
    XLB_STATUS1 = False
    XLB_STATUS2 = False
    XLB_STATUS3 = False
    funChecaExclusao = True
    If Not XLO_ITENS.EOF > 0 Then
        XLO_ITENS.MoveFirst
        Do While Not XLO_ITENS.EOF
            'não pode ser alterado porque o material já foi entregue
            If Not IsNull(XLO_ITENS!irsm_dt_Atendimento) Then
                XLB_STATUS1 = True
            End If
            'processo de compras concluido
            If Not IsNull(XLO_ITENS!irms_dt_Atendimento) Then
                XLB_STATUS2 = True
            'solicitação já foi analisada
            ElseIf XLO_ITENS!itso_tx_Status <> "S01" Then
                XLB_STATUS3 = True
            End If
            XLO_ITENS.MoveNext
        Loop
    End If
    XLO_ITENS.Close
    Set XLO_ITENS = Nothing
    
    XLT_MENSAGEM = ""
    If XLB_STATUS1 Then
        XLT_MENSAGEM = "A RM não pode ser " & XLT_MENSOPT & " porque existe material (com saldo em estoque) que já foi entregue"
    End If
    If XLB_STATUS2 Or XLB_STATUS3 Then
        If XLT_MENSAGEM <> "" Then
            XLT_MENSAGEM = XLT_MENSAGEM & " e "
        Else
            XLT_MENSAGEM = "A RM não pode ser " & XLT_MENSOPT & " porque "
        End If
        If XLB_STATUS3 Then
            XLT_MENSAGEM = XLT_MENSAGEM & "a solicitação de compra já foi analisada."
        Else
            XLT_MENSAGEM = XLT_MENSAGEM & "o processo de compra já foi concluído."
        End If
    End If
    If XLT_MENSAGEM <> "" Then
        funChecaExclusao = False
        XLT_MENSAGEM = XLT_MENSAGEM & "."
        MsgBox XLT_MENSAGEM, vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
 
    Exit Function
End Function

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
        XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_SQL = "SELECT * FROM ConsESTTelaRMs WHERE cere_cd_PcrOrigem='" & XFL_ALMOXARIFADO & "' "
        xLocalDescricao = "Requisição de Material"
        lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
        subCarregaDadosNV Adodc1, "", "rema_cd_codigo DESC", "", XGT_SQL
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

Private Sub CmdCancela_Click()
    If Not FunVerifica_Permissao("TelaRMs", "5") Then Exit Sub
    
    If Not funChecaExclusao("Cancelada") Then Exit Sub
    
    Call subExcluiCancela("C")
    
End Sub

Private Sub subExcluiCancela(XLT_OPCAO As String)
On Error GoTo TrataErro

    'XLT_OPCAO define se deve excluir ou cancelar a RM
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLL_CODSAIDA    As Long
    Dim XLL_CODSOLICITACAO  As Long
    Dim XLT_MENS        As String
    Dim XLB_TRANSACAO        As Boolean
    XLB_TRANSACAO = False
    
    
    
    If XLT_OPCAO = "E" Then
        XLT_MENS = "Confirma exclusão da RM ?"
    Else
        XLT_MENS = "Confirma cancelamento da RM ?"
    End If
    If MsgBox(XLT_MENS, vbQuestion + vbYesNo + vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then 'Confirma exclusão
        Screen.MousePointer = vbHourglass
        SubDesabilitaBotoes
        
        Conexao.BeginTrans
        XLB_TRANSACAO = True
        
        XGT_SQL = "SELECT * FROM consESTItensRM " & _
                    "WHERE rema_cd_codigo = " & Adodc1.Recordset.Fields("rema_cd_codigo").Value
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        XLL_CODSAIDA = -1
        XLL_CODSOLICITACAO = -1
        
        If Not XLO_ITENS.EOF Then
            If Not IsNull(XLO_ITENS!sama_nr_Ordem) Then
                XLL_CODSAIDA = XLO_ITENS!sama_nr_Ordem
            End If
            If Not IsNull(XLO_ITENS!soli_cd_codigo) Then
                XLL_CODSOLICITACAO = XLO_ITENS!soli_cd_codigo
            End If
        End If
        
        XLO_ITENS.Close
        Set XLO_ITENS = Nothing
        If XLT_OPCAO = "E" Then
            If XLL_CODSAIDA <> -1 Then
                Call subExcluirConsumo(XLL_CODSAIDA)
            End If
        Else
            XGT_SQL = "DELETE FROM ItensRMSaidaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CODSAIDA)
            Conexao.Execute XGT_SQL
        End If
        
        XGT_SQL = "DELETE FROM ItensRMSolicitacoes WHERE soli_cd_codigo = " & XLL_CODSOLICITACAO
        Conexao.Execute XGT_SQL
        If XLT_OPCAO = "E" Then
            XGT_SQL = "DELETE FROM ItensSolicitacoes WHERE soli_cd_codigo = " & XLL_CODSOLICITACAO
            Conexao.Execute XGT_SQL
            XGT_SQL = "DELETE FROM Solicitacoes WHERE soli_cd_codigo = " & XLL_CODSOLICITACAO
            Conexao.Execute XGT_SQL
            XGT_SQL = "DELETE FROM ItensRM WHERE rema_cd_codigo = " & Adodc1.Recordset!rema_cd_Codigo
            Conexao.Execute XGT_SQL
            XGT_SQL = "DELETE FROM RequisicoesMateriais WHERE rema_cd_codigo =" & Adodc1.Recordset!rema_cd_Codigo
            Conexao.Execute XGT_SQL
        End If
        
        If XLT_OPCAO = "C" Then
            XGT_SQL = "UPDATE RequisicoesMateriais SET rema_cd_cancelada = 'S' " & _
                        "WHERE rema_cd_codigo = " & Adodc1.Recordset.Fields("rema_cd_codigo").Value
            Conexao.Execute XGT_SQL
        End If
        
        Conexao.CommitTrans
        XLB_TRANSACAO = False
        
        If XLT_OPCAO = "E" Then
            FRM_QUANTID = funOperacaoQuantid("-")
        End If
        
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       
        SubHabilitaBotoes
        Screen.MousePointer = vbDefault
       
        If FunTabelaVazia(Adodc1) = True Then
            CmdAlterar.Enabled = False
            CmdExcluir.Enabled = False
            Cmdimprimir.Enabled = False
            CmdOrdem.Enabled = False
        End If
        
        TDBGrid1.Enabled = True
        TDBGrid1.SetFocus
        TDBGrid1.Col = 0
    End If
    
    Exit Sub
    
TrataErro:
    If XLB_TRANSACAO = True Then Conexao.RollbackTrans
    funTrataErros (ComMensagem)
            
End Sub

'Exclusão de regsitro
Private Sub CmdExcluir_Click()
    If Not FunVerifica_Permissao("TelaRMs", "4") Then Exit Sub
    
    If Not funChecaExclusao("Excluída") Then Exit Sub
    
    Call subExcluiCancela("E")
    
End Sub
Private Sub subExcluirConsumo(XLL_CODSAIDA As Long)
'    On Error GoTo TrataErro

'Variaveis
    Dim Houve_Erro As Integer
    Dim VLX_ITENS       As New XArray   'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLL_CODMATE     As Long
    Dim XLT_NATITEM     As String
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLO_CONSITSA    As ADODB.Recordset
    Dim XLO_EXCLUSAO    As ADODB.Recordset

    Houve_Erro = False

'SELECIONA OS DADOS DO ITEM
     XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & CStr(XLL_CODSAIDA)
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
                ' Linha alterada em 20/05/08 - Patrícia. Foi adicionada a função funTransfVirgPontoVariant ao valor XLO_CONSITSA!cons_vl_QuantUtilizada.Value
             Do While Not XLO_CONSITSA.EOF
                 XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                 "cons_vl_QuantSaida - " & funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value) & _
                 " WHERE cons_nr_Ordem=" & XLO_CONSITSA!cons_nr_Ordem.Value
                 Conexao.Execute XGT_SQL
                 XLO_CONSITSA.MoveNext
             Loop
             XLO_CONSITSA.Close
             Set XLO_CONSITSA = Nothing

'====================================================================================================================
'APAGA RELACAO CONSIGNACAO ITEM SAIDA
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
     Set XLO_ITENS = Nothing
     
'====================================================================================================================
'APAGA ITENS RELACIONADOS A ENTRADA
    XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & CStr(XLL_CODSAIDA)
    Conexao.Execute XGT_SQL
    XGT_SQL = "DELETE FROM ItensRMSaidaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CODSAIDA)
    Conexao.Execute XGT_SQL
    XGT_SQL = "DELETE FROM SaidaMateriais WHERE sama_nr_Ordem =" & CStr(XLL_CODSAIDA)
    Conexao.Execute XGT_SQL
    
    SubSaldoCMTotal VLX_ITENS, False, Adodc1.Recordset.Fields("rema_dt_Solicitacao")
    
    Exit Sub
TrataErro:
    funTrataErros (ComMensagem)
    Screen.MousePointer = vbDefault
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Requisições de Materiais (RM)")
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
    Set Formulario = TelaRMs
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

Private Sub CmdSituacao_Click()
    Chave = Adodc1.Recordset.Fields("rema_cd_codigo")
    XInserir = "S"
    SubDesabilitaBotoes
    TelaSituacaoRM.Show
    SubHabilitaBotoes
End Sub

Private Sub CmdFormulario_Click()
  SubImprimirFrmRM_Banco
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    If XInserir = "S" Then
        XInserir = ""
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
    End If
'    DatAlmoxarifado.Refresh
    Set Formulario = TelaRMs
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaRMs
    
    SubAjustaTelaLocQualiEst
    LblLegenda.Top = CboAlmoxarifado.Top - 200
    
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não há Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    'carrega grid
    subManutencaoJanelasAtivas "I", "TelaRMs"
    CboAlmoxarifado.BoundText = XFL_ALMOXARIFADO
    subContaReg Adodc1
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaRMs"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdSituacao.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
        CmdFormulario.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdSituacao.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
        CmdFormulario.Enabled = False
    End If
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
    Set Formulario = TelaRMs
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    SubHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, " ") - 1)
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
Private Sub CmdInserir_Click()
    If Not FunVerifica_Permissao("TelaRMs", "2") Then Exit Sub
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmRM.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
    FrmRM.Show 1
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
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdCancela.Enabled = False
    CmdSituacao.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdFormulario.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    If Not FunVerifica_Permissao("TelaRMs", "3") Then Exit Sub
    If Not funChecaExclusao("Alterada") Then Exit Sub
    Chave = Adodc1.Recordset.Fields("rema_cd_codigo")
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmRM.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
    FrmRM.Show 1
    Screen.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Cancelado").CellValue(Bookmark) = "S" Then
        RowStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.BoundText = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaRMs
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub


Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If FunNuloVal(TDBGrid1.Columns("Cancelado")) = "N" Then
        CmdCancela.Enabled = True
    Else
        CmdCancela.Enabled = False
    End If
End Sub

Sub SubImprimirFrmRM_Banco()
  Dim XLF_ValorTotal As Double

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'SELEÇÃO DA RM
  XGT_SELECAO = "rema_cd_Codigo = " & Adodc1.Recordset("rema_cd_Codigo").Value
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsESTItensRM WHERE " & XGT_SELECAO)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  'Calcula o valor total dos itens - não pode ser calculado no relatório
  'pois este campo fica no cabeçalho.
'  XGO_RSRELATORIO.MoveFirst
'  While Not XGO_RSRELATORIO.EOF
'    XLF_ValorTotal = XLF_ValorTotal + (XGO_RSRELATORIO("itrm_vl_ValorUnitario").Value * _
'      XGO_RSRELATORIO("itrm_nr_quantidade").Value)
'    XGO_RSRELATORIO.MoveNext
'  Wend
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\FrmRM_Banco.rpt")
    
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("F_CCDest").Text = Chr(34) & Adodc1.Recordset("PCRDestino").Value & Chr(34)
    .GetItemByName("F_DataSol").Text = Chr(34) & Adodc1.Recordset("rema_dt_Solicitacao").Value & Chr(34)
    .GetItemByName("F_NrDoc").Text = Chr(34) & Adodc1.Recordset("rema_cd_Codigo").Value & Chr(34)
    .GetItemByName("F_Solicitante").Text = Chr(34) & Adodc1.Recordset("Solicitante").Value & Chr(34)
'    .GetItemByName("F_ValorTotal").Text = FunTrataFloat(XLF_ValorTotal)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Sub SubImprimirFrmRM_Vazio()
  Dim XLF_ValorTotal As Double

'  XGT_SELECAO = ""
'  XGT_CONJUNCAO = ""

  'SELEÇÃO DA RM
'  XGT_SELECAO = "rema_cd_Codigo = " & Adodc1.Recordset("rema_cd_Codigo").Value
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsESTItensRM ")
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  'Calcula o valor total dos itens - não pode ser calculado no relatório
  'pois este campo fica no cabeçalho.
'  XGO_RSRELATORIO.MoveFirst
'  While Not XGO_RSRELATORIO.EOF
'    XLF_ValorTotal = XLF_ValorTotal + (XGO_RSRELATORIO("itrm_vl_ValorUnitario").Value * _
'      XGO_RSRELATORIO("itrm_nr_quantidade").Value)
'    XGO_RSRELATORIO.MoveNext
'  Wend
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\FrmRM_Vazio.rpt")
    
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  XGR_RELATORIO.FormulaFields.GetItemByName("Codigo").Text = PCodEmpresa
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  XGO_RSCABECALHO.Close
  
End Sub
