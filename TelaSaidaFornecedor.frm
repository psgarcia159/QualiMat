VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaSaidaFornecedor 
   Caption         =   "Manutenção e Consulta Devolução ao Fornecedor"
   ClientHeight    =   4545
   ClientLeft      =   1800
   ClientTop       =   2805
   ClientWidth     =   8880
   Icon            =   "TelaSaidaFornecedor.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaSaidaFornecedor.frx":08CA
      Height          =   3075
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5424
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data da Devolução"
      Columns(0).DataField=   "sama_dt_Saida"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Fornecedor"
      Columns(1).DataField=   "focl_tx_Fantasia"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Nº da NF"
      Columns(2).DataField=   "sama_nr_NotaFiscal"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Série"
      Columns(3).DataField=   "sama_nr_Serie"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Nº de Ordem"
      Columns(4).DataField=   "sama_nr_Ordem"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Nº da NF Devolução"
      Columns(5).DataField=   "sama_nr_Requisicao"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Valor Total"
      Columns(6).DataField=   "sama_vl_TotalSaida"
      Columns(6).NumberFormat=   "###,##0.#0"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1879"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1799"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=5371"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=5292"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=512"
      Splits(0)._ColumnProps(13)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(1)._MinWidth=77205704"
      Splits(0)._ColumnProps(16)=   "Column(2).Width=1799"
      Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=1720"
      Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(2)._MinWidth=77205704"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=1032"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=953"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=512"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(3)._MinWidth=78665500"
      Splits(0)._ColumnProps(30)=   "Column(4).Width=1349"
      Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=1270"
      Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(4)._MinWidth=78665500"
      Splits(0)._ColumnProps(37)=   "Column(5).Width=1879"
      Splits(0)._ColumnProps(38)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._WidthInPix=1799"
      Splits(0)._ColumnProps(40)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(6).Width=1588"
      Splits(0)._ColumnProps(44)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(45)=   "Column(6)._WidthInPix=1508"
      Splits(0)._ColumnProps(46)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(47)=   "Column(6)._ColStyle=514"
      Splits(0)._ColumnProps(48)=   "Column(6).Order=7"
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
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=50,.parent=87,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=16,.parent=87,.alignment=1"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=13,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=14,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=15,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=46,.parent=87,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=20,.parent=87,.alignment=1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=24,.parent=87,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=32,.parent=87,.alignment=1"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=91"
      _StyleDefs(60)  =   "Named:id=33:Normal"
      _StyleDefs(61)  =   ":id=33,.parent=0"
      _StyleDefs(62)  =   "Named:id=34:Heading"
      _StyleDefs(63)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(64)  =   ":id=34,.wraptext=-1"
      _StyleDefs(65)  =   "Named:id=35:Footing"
      _StyleDefs(66)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(67)  =   "Named:id=36:Selected"
      _StyleDefs(68)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(69)  =   "Named:id=37:Caption"
      _StyleDefs(70)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(71)  =   "Named:id=38:HighlightRow"
      _StyleDefs(72)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=39:EvenRow"
      _StyleDefs(74)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(75)  =   "Named:id=40:OddRow"
      _StyleDefs(76)  =   ":id=40,.parent=33"
      _StyleDefs(77)  =   "Named:id=41:RecordSelector"
      _StyleDefs(78)  =   ":id=41,.parent=34"
      _StyleDefs(79)  =   "Named:id=42:FilterBar"
      _StyleDefs(80)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   4080
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
      _ExtentY        =   661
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
         Left            =   120
         TabIndex        =   3
         Top             =   15
         Width           =   1020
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
         Left            =   1350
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
         Left            =   2610
         TabIndex        =   5
         Top             =   15
         Width           =   1020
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
         Left            =   3855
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
         Left            =   5115
         TabIndex        =   7
         Top             =   15
         Width           =   1020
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
         Left            =   6375
         TabIndex        =   8
         Top             =   15
         Width           =   1020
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
         Left            =   7635
         TabIndex        =   9
         Top             =   15
         Width           =   1020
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
      Bindings        =   "TelaSaidaFornecedor.frx":08DF
      Height          =   315
      Left            =   2820
      TabIndex        =   1
      Top             =   3240
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "sama_dt_Saida"
      BoundColumn     =   "sama_nr_Ordem"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaSaidaFornecedor.frx":08F4
      Height          =   315
      Left            =   2820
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
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1725
      TabIndex        =   12
      Top             =   3660
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Data da Saída:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   900
      TabIndex        =   11
      Top             =   3300
      Width           =   1770
   End
End
Attribute VB_Name = "TelaSaidaFornecedor"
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
        XGT_SQL = "SELECT * FROM ConsESTSaidaFornecedor WHERE CrOrigem='" & _
            XFL_ALMOXARIFADO & "' " & "AND sama_cd_NaturezaDocumento = '2'"
        xLocalDescricao = "Data da Devolução"
        lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
        subCarregaDadosNV Adodc1, "", "sama_dt_Saida", "", XGT_SQL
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
    Dim Houve_Erro As Integer
    Dim VLX_ITENS       As New XArray   'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLL_CODMATE     As Long
    Dim XLT_NATITEM     As String
    Dim XLO_ITENS       As ADODB.Recordset
    Dim XLL_CODITEM     As Long
    
    Houve_Erro = False

   '***************CONTABILIDADE*******************
   'verificar se possui módulo de contabilidade e  exporta base provisão
    If XGT_TIPOEXPORTACAO = "PC" Then
        If funMesFechado(TDBGrid1.Columns("Data da Devolução")) <> "A" Then
            MsgBox "Não é possível excluir a Devolução selecionada, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
   '***********************************************
    SubDesabilitaBotoes
    If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo + _
    vbDefaultButton2 + vbApplicationModal, "CUIDADO") = vbYes Then 'Confirma exclusão

        Screen.MousePointer = vbHourglass
'        On Error GoTo RotuloErro
        'SELECIONA OS DADOS DO ITEM
        XGT_SQL = "SELECT * FROM SaidaMateriais, ItensSaida WHERE SaidaMateriais.sama_nr_Ordem = " _
            & Adodc1.Recordset.Fields("sama_nr_Ordem").Value & " AND SaidaMateriais.sama_nr_ordem=" & _
            " ItensSaida.sama_nr_ordem"
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 14
        XGI_INDICE = -1
        Do While Not XLO_ITENS.EOF
            XGI_INDICE = XGI_INDICE + 1
            VLX_ITENS(XGI_INDICE, 0) = FunNulo(XLO_ITENS!enma_nr_Ordem.Value)
            VLX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!focl_cd_forncli.Value)
            VLX_ITENS(XGI_INDICE, 2) = FunConverteUnContrPadrao(XLO_ITENS!mate_cd_Reduzido.Value, _
                XLO_ITENS!unfo_cd_UnidadeFornecimento, XLO_ITENS!itsa_vl_QuantSaida)
            VLX_ITENS(XGI_INDICE, 9) = XLO_ITENS!mate_cd_Reduzido.Value
            VLX_ITENS(XGI_INDICE, 14) = XLO_ITENS!itsa_cd_NaturezaItem.Value
            
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close

        Conexao.BeginTrans
        'apaga nota de devolução no financeiro
'        XGT_SQL = "DELETE FROM NotaFiscalDevolucao WHERE sama_nr_Ordem = " & Adodc1.Recordset.Fields("sama_nr_Ordem").Value
'        Conexao.Execute XGT_SQL

        If Not funExcluiFinanceiro(Adodc1.Recordset.Fields("sama_nr_Ordem"), CLng(FunNuloVal(Adodc1.Recordset.Fields("nofi_cd_NotaFiscal")))) Then
            Conexao.RollbackTrans
            Exit Sub
        End If
        
        'refaz saldo de consignação
        For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
            If VLX_ITENS(XGI_INDICE, 14) = "C" Then
                'pega numero do item na entrada
                XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_ordem=" & _
                    VLX_ITENS(XGI_INDICE, 0) & " AND mate_cd_reduzido=" & _
                    VLX_ITENS(XGI_INDICE, 9)
                SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
                If Not XLO_ITENS.EOF Then
                    XLL_CODITEM = XLO_ITENS!iten_cd_Codigo
                End If
                XLO_ITENS.Close
                XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantEntrada = cons_vl_QuantEntrada + " & _
                    VLX_ITENS(XGI_INDICE, 2) & " WHERE mate_cd_Reduzido = " & _
                    VLX_ITENS(XGI_INDICE, 9) & " AND focl_cd_FornCli=" & _
                    VLX_ITENS(XGI_INDICE, 1) & " AND iten_cd_Codigo=" & _
                    XLL_CODITEM & " AND enma_nr_Ordem=" & _
                    VLX_ITENS(XGI_INDICE, 0)
                Conexao.Execute XGT_SQL
            End If
        Next
        'APAGA ITENS RELACIONADOS A saida
        XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & Adodc1.Recordset.Fields("sama_nr_Ordem").Value
        Conexao.Execute XGT_SQL
        
        'CONTABILIDADE
        XGT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Adodc1.Recordset.Fields("sama_nr_Ordem")) & " AND " & _
                          "lanc_tx_Origem = 'EO' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XGT_SQL
        
        'APAGA saida
        XGT_SQL = "DELETE FROM SaidaMateriais WHERE sama_nr_Ordem =" & Adodc1.Recordset.Fields("sama_nr_Ordem")
        Conexao.Execute XGT_SQL
        SubSaldoCMTotal VLX_ITENS, False, TDBGrid1.Columns("Data da Devolução")
        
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
Private Function funExcluiFinanceiro(XLL_CODDEVOLUCAO As Long, XLL_CODNF As Long) As Boolean
'variaveis
    Dim XLO_QUALIFIN As Object          'RecordSet para tabelas do Qualifin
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
    Dim XLO_NOTAFISCAL  As Object
    Dim XLO_DUPLICATA  As Object
    Dim XLT_NRFATURA    As String
    
    'CASO O SISTEMA FINANCEIRO ESTEJA INTERLIGADO
    funExcluiFinanceiro = True
    'Se não houver código da Nota no Financeiro retorna sem apagar no financeiro
    If XLL_CODNF = 0 Then
        Exit Function
    End If
    If XGB_PQUALIFIN Then
        
        'Verifica situação da Nota no Financeiro para ver se pode excluí-la
        'VERIFICA SE A NF JÁ FOI REALIZADA
        XGT_SQL = "SELECT * FROM NotasFiscais " & _
                    "WHERE empr_cd_empresa=" & CStr(PCodEmpresa) & " AND " & _
                          "nofi_cd_NotaFiscal = " & CStr(XLL_CODNF)
        SubQOpenRecordset XLO_NOTAFISCAL, XGT_SQL, Estatico
        If Not XLO_NOTAFISCAL.EOF Then
            XLT_NRFATURA = FunNulo(XLO_NOTAFISCAL.Fields("nofi_nr_fatura"))
            XLL_NUMNOTAQUALIFIN = FunNulo(XLO_NOTAFISCAL.Fields("nofi_cd_NotaGlosaDev"))
            XGT_SQL = "SELECT * FROM NotasFiscais " & _
                        "WHERE empr_cd_empresa=" & CStr(PCodEmpresa) & " AND " & _
                              "nofi_cd_NotaFiscal = " & CStr(XLL_NUMNOTAQUALIFIN)
            SubQOpenRecordset XLO_NOTAFISCAL, XGT_SQL, Estatico
            XLL_NUMFATORIGINAL = XLO_NOTAFISCAL!nofi_nr_fatura   'Número da fatura da NF de compra
            If XLO_NOTAFISCAL.Fields("nofi_tx_status") = "R" Then
                MsgBox "A Nota Fiscal já foi Paga pelo Financeiro" & Chr(10) & _
                "Esta Devolução não pode ser excluída, " & Chr(10) & _
                "Favor entrar em contato como o Financeiro", vbCritical + _
                vbOKOnly + vbApplicationModal, "ATENÇÃO"
                XLO_NOTAFISCAL.Close
                funExcluiFinanceiro = False
                Exit Function
            End If

            'VERIFICA SE EXISTE DUPLICATA REALIZADA
            XGT_SQL = "SELECT * FROM Duplicatas " & _
                          "WHERE dupl_nr_fatura=" & XLL_NUMFATORIGINAL & " AND " & _
                                "dupl_tx_Status='R'"
            SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico
            If Not XLO_DUPLICATA.EOF Then
                MsgBox "A Nota Fiscal já possui Duplicata paga." & Chr(10) & _
                "Esta Devolução não pode ser excluída, " & Chr(10) & _
                "Favor entrar em contato como o Financeiro", vbCritical + _
                vbOKOnly + vbApplicationModal, "ATENÇÃO"
                XLO_DUPLICATA.Close
                XLO_NOTAFISCAL.Close
                funExcluiFinanceiro = False
                Exit Function
            End If
            XLO_DUPLICATA.Close
            XLO_NOTAFISCAL.Close
        End If
        
        'Exclui os arquivos do financeiro relacionados com a NF de Glosa
        Conexao.Execute _
          "DELETE Distribuicao WHERE nofi_cd_NotaFiscal = " & CStr(XLL_CODNF)
        If XLT_NRFATURA <> "" Then
            Conexao.Execute _
                "DELETE Duplicatas WHERE dupl_nr_fatura = " & XLT_NRFATURA
            Conexao.Execute _
                "DELETE NotasFiscais WHERE nofi_nr_fatura = " & XLT_NRFATURA
        End If
       '*****************************************
        
'        'Prepara Distribuição
'        GrdItens.MoveFirst
'        VLX_CONTCAT.ReDim 0, 0, 0, 2
'        XLL_CONT = 0
'        XLT_DISTRIBUIDO = "N"
'        Do While Not GrdItens.EOF
'            'Achar a categoria para definir o CR
'            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Materiais WHERE mate_cd_Reduzido = " & GrdItens.Columns("mate_cd_reduzido"), Estatico
'            XLT_CONTCAT = funContCat(XLO_QUALIFIN!cate_cd_categoria)
'            XLO_QUALIFIN.Close
'            If XLL_CONT = 0 Then
'                XLB_ACHOU = False
'            Else
'                XLB_ACHOU = False
'                For XLI_X = 0 To (XLL_CONT - 1)
'                    If VLX_CONTCAT(XLI_X, 0) = XLT_CONTCAT Then
'                        XLB_ACHOU = True
'                        subSetaVal VLX_CONTCAT, XLI_X, 1, (VLX_CONTCAT(XLI_X, 1) + CDbl(GrdItens.Columns("ValUnitDistribuido")) * CDbl(GrdItens.Columns("Quantidade a devolver")))
'                    End If
'                Next
'            End If
'            If Not XLB_ACHOU Then
'                XLL_CONT = XLL_CONT + 1
'                VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
'                subSetaVal VLX_CONTCAT, XLI_X, 0, XLT_CONTCAT
'                subSetaVal VLX_CONTCAT, XLI_X, 1, CDbl(GrdItens.Columns("ValUnitDistribuido")) * CDbl(GrdItens.Columns("Quantidade a devolver"))
'            End If
'            GrdItens.MoveNext
'        Loop
'        GrdItens.MoveFirst
'        If XLL_CONT > 1 Then
'            XLT_DISTRIBUIDO = "S"
'        End If
'
'        'GERA O NOVO Nº DA FATURA PARA o QUALIFIN
'        XLL_FATURA = FunPegaGuardaUltimo("F")
'
'        'CÓDIGO DO TIPO DE DOCUMENTO 'DEVOLUCAO FORNECEDOR'
'        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM TipoDocumentos WHERE tido_tx_Sigla= 'NFDE'", Estatico
'        XLI_CODTIPODOC = XLO_QUALIFIN!tido_cd_tipodoc
'        XLO_QUALIFIN.Close
    
        'Pegar o Código da NF de Origem
'        XLL_NUMNOTAQUALIFIN = DatNotas.Recordset.Fields("nofi_cd_NotaFiscal")
'        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & Str(XLL_NUMNOTAQUALIFIN), Estatico
'        XLL_NUMFATORIGINAL = XLO_QUALIFIN!nofi_nr_fatura   'Número da fatura da NF de compra
'        XLO_QUALIFIN.Close
        
'        'NOTA FISCAL -  INCLUSÃO OU ALTERAÇÃO
'        XGT_SQL = "SELECT * FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa & _
'                  " AND nofi_cd_NotaFiscal = -1"
'        SubQOpenRecordset XLO_QUALIFIN, XGT_SQL, Dinamico
'        XLO_QUALIFIN.AddNew
'
'        XLT_NUMDOC = Format(FunPegaGuardaUltimo("D"), "A000000000")
'
'        XLO_QUALIFIN!nofi_tx_tipomov = "E"
'        XLO_QUALIFIN!nofi_tx_status = "R"
'        XLO_QUALIFIN!nofi_nr_documento = XLT_NUMDOC
'        XLO_QUALIFIN!focl_cd_FornCli = CboFornecedor.BoundText
'        XLO_QUALIFIN!nofi_tx_serie = "U"
'        XLO_QUALIFIN!tido_cd_tipodoc = XLI_CODTIPODOC
'        XLO_QUALIFIN!nofi_dt_entrada = DtpDTMovimento.Value
'        XLO_QUALIFIN!nofi_dt_emissao = DtpDTMovimento.Value
'        XLO_QUALIFIN!nofi_tx_historico = Left(("DEVOLUÇÃO A FORNECEDOR  REFERENTE FATURA " & CStr(XLL_NUMFATORIGINAL)), 60)
'        XLO_QUALIFIN!nofi_vl_valor = CDbl(LblValTotNFD.Caption)
'        XLO_QUALIFIN!nofi_tx_distribuir = XLT_DISTRIBUIDO
'        XLO_QUALIFIN!nofi_nr_fatura = XLL_FATURA
'        XLO_QUALIFIN!nofi_tx_tipofatura = "2"
'        XLO_QUALIFIN!empr_cd_Empresa = PCodEmpresa
'        XLO_QUALIFIN!nofi_cd_NotaGlosaDev = XLL_NUMNOTAQUALIFIN
'        XLO_QUALIFIN!nofi_tx_PendEstoque = "N"
'
'        XLO_QUALIFIN.Update
'
'        XLL_CODNOTA = XLO_QUALIFIN!nofi_cd_NotaFiscal
'        XLO_QUALIFIN.Close
        
'        'Gravar número da nota de glosa (Financeiro) na Saída do Sistema de Estoque
'        Conexao.Execute _
'          "UPDATE SaidaMateriais SET " & _
'                      "nofi_cd_NotaFiscal = " & CStr(XLL_CODNOTA) & _
'               "WHERE  sama_nr_ordem = " & CStr(XLL_CODDEVOLUCAO)
        
        'Limpar número da nota de glosa na fatura original
        Conexao.Execute _
          "UPDATE NotasFiscais SET " & _
                      "nofi_cd_NotaGlosaDev = Null " & _
               "WHERE  nofi_cd_notafiscal = " & CStr(XLL_NUMNOTAQUALIFIN) & " AND " & _
                      "empr_cd_empresa = " & CStr(PCodEmpresa)
        
        'Grava Duplicata
'        XLT_NUMDOCRECEBIMENTO = Format(FunPegaGuardaUltimo("PR"), "A00000")
'
'        SubQOpenRecordset XLO_QUALIFIN, "SELECT count(dupl_nr_duplicata) AS NumDup, sum(dupl_vl_valor) AS TotFat FROM duplicatas WHERE dupl_nr_fatura =" & Str(XLL_NUMFATORIGINAL), Estatico
'        XLL_NUMDUP = XLO_QUALIFIN!NumDup
'        XLF_TOTFAT = XLO_QUALIFIN!TotFat
'        XLO_QUALIFIN.Close
'
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM duplicatas WHERE dupl_nr_fatura =" & Str(XLL_NUMFATORIGINAL), Dinamico
        Do While Not XLO_QUALIFIN.EOF
            'Altera Duplicata no documento Original
            XLO_QUALIFIN!dupl_vl_valor = XLO_QUALIFIN!dupl_vl_valor + XLO_QUALIFIN!dupl_vl_GlosaDevolucao - 0
            XLO_QUALIFIN!dupl_vl_GlosaDevolucao = 0
            XLO_QUALIFIN.Update
            
            XLO_QUALIFIN.MoveNext
        Loop
        XLO_QUALIFIN.Close
    
        'Altera Distribuição no documento Original
        Conexao.Execute _
            "UPDATE Distribuicao SET " & _
                 "dist_vl_valor = dist_vl_valor + dist_vl_GlosaDevolucao " & ", " & _
                 "dist_vl_GlosaDevolucao = 0" & _
            "WHERE nofi_cd_notafiscal = " & CStr(XLL_NUMNOTAQUALIFIN)
        
    End If
End Function

'impressão da listagem
Private Sub CmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Devoluçôes para o Fornecedor")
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
    Set Formulario = TelaSaidaFornecedor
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
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
'    DatAlmoxarifado.Refresh
    XGT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
    Set Formulario = TelaSaidaFornecedor
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaSaidaFornecedor
    
    SubAjustaTelaLocQualiEst
    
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
        MsgBox "O Centro de Custo não controla estoque e não Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    'carrega grid
    subManutencaoJanelasAtivas "I", "TelaSaidaFornecedor"
    CboAlmoxarifado.BoundText = XFL_ALMOXARIFADO
    subContaReg Adodc1
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaSaidaFornecedor"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdInserir.Enabled = True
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
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    SubDesabilitaBotoes
    Set Formulario = TelaSaidaFornecedor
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
Private Sub CmdInserir_Click()
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    Screen.MousePointer = vbHourglass
    FrmDevFornecedor.XFT_CODALMOXARIFADO = XFL_ALMOXARIFADO
    FrmDevFornecedor.Show 1
    Screen.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    Dim XLO_CHECAGEM As Object   'Recordset para cehcagem do status da NF
    
    Ordem = "sama_nr_Ordem"
    xLocalDescricao = "Nº de Ordem"
    Chave = Adodc1.Recordset.Fields(Ordem)
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
'    Screen.MousePointer = vbHourglass
   '***************CONTABILIDADE*******************
   'verificar se possui módulo de contabilidade e  exporta base provisão
    If XGT_TIPOEXPORTACAO = "PC" Then
        If funMesFechado(TDBGrid1.Columns("Data da Devolução")) <> "A" Then
            MsgBox "Não é possível alterar a Devolução selecionada, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            XInserir = "C"
        End If
    End If
   '***********************************************
If PCliente <> "APAE" Then
    XGT_SQL = "SELECT * FROM NotasFiscais " & _
              "WHERE focl_cd_FornCli=" & Adodc1.Recordset.Fields("focl_cd_forncli") & _
                " AND nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & " AND empr_cd_empresa = " & CStr(PCodEmpresa)
Else
'07/12/09 - Se o cliente for Apae, procura os dados da nota pelo número da requisição já que o sistema de estoque não é vinculado ao sistema financeiro.
     XGT_SQL = "SELECT * FROM NotasFiscais " & _
           "WHERE focl_cd_FornCli=" & Adodc1.Recordset.Fields("focl_cd_forncli") & _
             " AND nofi_nr_documento = '" & Adodc1.Recordset.Fields("sama_nr_Requisicao") & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
End If
    SubQOpenRecordset XLO_CHECAGEM, XGT_SQL, Estatico
    If Not XLO_CHECAGEM.EOF Then
        If XLO_CHECAGEM!nofi_tx_Status = "R" Then
            MsgBox "Não é possível alterar a Devolução selecionada, pois o status da nota está como REALIZADA. " _
                + Chr(13) + "Entre em contato com o Financeiro.", vbCritical, "ATENÇÃO"
            XInserir = "C"
        End If
    End If
    XLO_CHECAGEM.Close
        
    FrmDevFornecedor.XFT_CODALMOXARIFADO = XFL_ALMOXARIFADO
    FrmDevFornecedor.Show 1
'    Screen.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.BoundText = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaSaidaFornecedor
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub


