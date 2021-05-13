VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaInventario 
   Caption         =   "Manutenção do Inventário de Materiais"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   1350
   ClientWidth     =   8775
   Icon            =   "TelaInventario.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8775
   WindowState     =   2  'Maximized
   Begin MSDataListLib.DataCombo CboLocalizar 
      Bindings        =   "TelaInventario.frx":0ECA
      Height          =   315
      Left            =   2565
      TabIndex        =   1
      Top             =   3090
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "mate_tx_NomeGenerico"
      BoundColumn     =   "mate_cd_reduzido"
      Text            =   ""
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   750
      Left            =   15
      TabIndex        =   15
      Top             =   3810
      Width           =   8895
      _Version        =   65536
      _ExtentX        =   15690
      _ExtentY        =   1323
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
      Begin VB.CommandButton CmdLimpar 
         Caption         =   "&Limpar um Material"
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
         Left            =   4530
         TabIndex        =   5
         Top             =   15
         Width           =   2100
      End
      Begin VB.CommandButton CmdDesfazer 
         Caption         =   "&Desfazer Alteração"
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
         TabIndex        =   6
         Top             =   15
         Width           =   2010
      End
      Begin VB.CommandButton CmdGravar 
         Caption         =   "&Gravar Alterações"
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
         TabIndex        =   7
         Top             =   405
         Width           =   1740
      End
      Begin VB.CommandButton CmdRelatorio 
         Caption         =   "&Relatório Divergências"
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
         TabIndex        =   3
         Top             =   15
         Width           =   2205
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
         Left            =   3870
         TabIndex        =   9
         Top             =   405
         Width           =   1290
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
         Left            =   5235
         TabIndex        =   10
         Top             =   405
         Width           =   1290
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
         Left            =   6600
         TabIndex        =   11
         Top             =   405
         Width           =   1155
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
         Left            =   7830
         TabIndex        =   12
         Top             =   405
         Width           =   1020
      End
      Begin VB.CommandButton CmdAjuste 
         Caption         =   "&Ajustar Inventário"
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
         Left            =   1875
         TabIndex        =   8
         Top             =   405
         Width           =   1920
      End
      Begin VB.CommandButton CmdLimpaInventario 
         Caption         =   "&Novo Inventário"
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
         Left            =   2475
         TabIndex        =   4
         Top             =   15
         Width           =   1845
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
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaInventario.frx":0EDF
      Height          =   315
      Left            =   2565
      TabIndex        =   2
      Top             =   3450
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
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaInventario.frx":0EFD
      Height          =   3015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5318
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Reduzido"
      Columns(0).DataField=   "CodigoReduzido"
      Columns(0).NumberFormat=   "FormatText Event"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Material"
      Columns(1).DataField=   "mate_tx_NomeGenerico"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Un. Contr."
      Columns(2).DataField=   "UnPadrao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Código Estoque"
      Columns(3).DataField=   "CodEstoque"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Data do Inventário"
      Columns(4).DataField=   "slma_dt_Inventario"
      Columns(4).NumberFormat=   "dd/MM/yyyy"
      Columns(4).EditMask=   "##/##/####"
      Columns(4).EditMaskUpdate=   -1  'True
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Saldo Comprado"
      Columns(5).DataField=   "slma_vl_InventarioNormal"
      Columns(5).NumberFormat=   "###,##0.###0"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Saldo Doado"
      Columns(6).DataField=   "slma_vl_InventarioDoacao"
      Columns(6).NumberFormat=   "###,##0.###0"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Saldo Consignado"
      Columns(7).DataField=   "slma_vl_InventarioConsignacao"
      Columns(7).NumberFormat=   "###,##0.###0"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor Unitário"
      Columns(8).DataField=   "VlUnitario"
      Columns(8).NumberFormat=   "###,##0.###0"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "CMNacional"
      Columns(9).DataField=   "slma_vl_CustoMedioNacional"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "CMIndexado"
      Columns(10).DataField=   "slma_vl_CustoMedioIndexado"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "CodReduzido"
      Columns(11).DataField=   "mate_cd_Reduzido"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "slma_vl_CustoMedioNacional"
      Columns(12).DataField=   "slma_vl_CustoMedioNacional"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "slma_vl_CustoMedioIndexado"
      Columns(13).DataField=   "slma_vl_CustoMedioIndexado"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "CodReduzido"
      Columns(14).DataField=   "mate_cd_Reduzido"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Status"
      Columns(15).DataField=   "slma_bl_inventario"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "FLAG"
      Columns(16).DataField=   "slma_tx_FlagAjusteInventario"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   17
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).Size  =   217
      Splits(0).Size.vt=   2
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=17"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1561"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1482"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8705"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(11)=   "Column(1).Width=11933"
      Splits(0)._ColumnProps(12)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._WidthInPix=11853"
      Splits(0)._ColumnProps(14)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=8704"
      Splits(0)._ColumnProps(16)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(17)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(18)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(19)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=1111"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=1032"
      Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=8705"
      Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
      Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(28)=   "Column(3).Width=2514"
      Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=2434"
      Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=8705"
      Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
      Splits(0)._ColumnProps(35)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(37)=   "Column(4).Width=1852"
      Splits(0)._ColumnProps(38)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(4)._WidthInPix=1773"
      Splits(0)._ColumnProps(40)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(4)._ColStyle=8705"
      Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=1693"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1614"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(49)=   "Column(5).FetchStyle=1"
      Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(51)=   "Column(6).Width=1217"
      Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=1138"
      Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=514"
      Splits(0)._ColumnProps(56)=   "Column(6).FetchStyle=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=1931"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=1852"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=514"
      Splits(0)._ColumnProps(63)=   "Column(7).FetchStyle=1"
      Splits(0)._ColumnProps(64)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(65)=   "Column(8).Width=873"
      Splits(0)._ColumnProps(66)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(8)._WidthInPix=794"
      Splits(0)._ColumnProps(68)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=8706"
      Splits(0)._ColumnProps(70)=   "Column(8).FetchStyle=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(8)._MinWidth=163440400"
      Splits(0)._ColumnProps(73)=   "Column(9).Width=1958"
      Splits(0)._ColumnProps(74)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(9)._WidthInPix=1879"
      Splits(0)._ColumnProps(76)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(77)=   "Column(9).AllowSizing=0"
      Splits(0)._ColumnProps(78)=   "Column(9)._ColStyle=516"
      Splits(0)._ColumnProps(79)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(80)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(81)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(82)=   "Column(9)._MinWidth=76117744"
      Splits(0)._ColumnProps(83)=   "Column(10).Width=1879"
      Splits(0)._ColumnProps(84)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(10)._WidthInPix=1799"
      Splits(0)._ColumnProps(86)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(10)._ColStyle=516"
      Splits(0)._ColumnProps(88)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(89)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(90)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(91)=   "Column(10)._MinWidth=76117744"
      Splits(0)._ColumnProps(92)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(93)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(95)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(97)=   "Column(11)._ColStyle=516"
      Splits(0)._ColumnProps(98)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(99)=   "Column(11).AllowFocus=0"
      Splits(0)._ColumnProps(100)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(101)=   "Column(11)._MinWidth=76117744"
      Splits(0)._ColumnProps(102)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(103)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(104)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(105)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(106)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(107)=   "Column(12)._ColStyle=516"
      Splits(0)._ColumnProps(108)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(109)=   "Column(12).AllowFocus=0"
      Splits(0)._ColumnProps(110)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(111)=   "Column(12)._MinWidth=76117744"
      Splits(0)._ColumnProps(112)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(113)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(114)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(115)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(116)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(117)=   "Column(13)._ColStyle=516"
      Splits(0)._ColumnProps(118)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(119)=   "Column(13).AllowFocus=0"
      Splits(0)._ColumnProps(120)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(121)=   "Column(13)._MinWidth=76117744"
      Splits(0)._ColumnProps(122)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(123)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(124)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(125)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(126)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(127)=   "Column(14)._ColStyle=516"
      Splits(0)._ColumnProps(128)=   "Column(14).Visible=0"
      Splits(0)._ColumnProps(129)=   "Column(14).AllowFocus=0"
      Splits(0)._ColumnProps(130)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(131)=   "Column(14)._MinWidth=76117744"
      Splits(0)._ColumnProps(132)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(133)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(134)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(135)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(136)=   "Column(15)._ColStyle=516"
      Splits(0)._ColumnProps(137)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(138)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(139)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(140)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(141)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(142)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(143)=   "Column(16)._ColStyle=516"
      Splits(0)._ColumnProps(144)=   "Column(16).Visible=0"
      Splits(0)._ColumnProps(145)=   "Column(16).Order=17"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=87,.alignment=2,.wraptext=-1,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=87,.alignment=0,.wraptext=-1,.locked=-1"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=70,.parent=87,.alignment=2,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=78,.parent=87,.alignment=2,.wraptext=-1,.locked=-1"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=2,.locked=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=32,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=50,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=47,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=48,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=49,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=110,.parent=87,.alignment=1,.locked=-1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=107,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=108,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=109,.parent=91"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=58,.parent=87"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=88"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=89"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=91"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=82,.parent=87"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=88"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=89"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=91"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=102,.parent=87"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=99,.parent=88"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=100,.parent=89"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=101,.parent=91"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=16,.parent=87"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=13,.parent=88"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=14,.parent=89"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=15,.parent=91"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=74,.parent=87"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=71,.parent=88"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=72,.parent=89"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=73,.parent=91"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=106,.parent=87"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=103,.parent=88"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=104,.parent=89"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=105,.parent=91"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=20,.parent=87"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=17,.parent=88"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=18,.parent=89"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=19,.parent=91"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=24,.parent=87"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=21,.parent=88"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=22,.parent=89"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=23,.parent=91"
      _StyleDefs(104) =   "Named:id=33:Normal"
      _StyleDefs(105) =   ":id=33,.parent=0"
      _StyleDefs(106) =   "Named:id=34:Heading"
      _StyleDefs(107) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(108) =   ":id=34,.wraptext=-1"
      _StyleDefs(109) =   "Named:id=35:Footing"
      _StyleDefs(110) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(111) =   "Named:id=36:Selected"
      _StyleDefs(112) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(113) =   "Named:id=37:Caption"
      _StyleDefs(114) =   ":id=37,.parent=34,.alignment=2,.locked=0"
      _StyleDefs(115) =   "Named:id=38:HighlightRow"
      _StyleDefs(116) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(117) =   "Named:id=39:EvenRow"
      _StyleDefs(118) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(119) =   "Named:id=40:OddRow"
      _StyleDefs(120) =   ":id=40,.parent=33"
      _StyleDefs(121) =   "Named:id=41:RecordSelector"
      _StyleDefs(122) =   ":id=41,.parent=34"
      _StyleDefs(123) =   "Named:id=42:FilterBar"
      _StyleDefs(124) =   ":id=42,.parent=33"
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid2 
      Height          =   3015
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Visible         =   0   'False
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5318
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Reduzido"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "FormatText Event"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Material"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Un. Contr."
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Código Estoque"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Data do Inventário"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "dd/MM/yyyy"
      Columns(4).EditMask=   "##/##/####"
      Columns(4).EditMaskUpdate=   -1  'True
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Saldo Comprado"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "###,##0.###0"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Saldo Doado"
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "###,##0.###0"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Saldo Consignado"
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "###,##0.###0"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor Unitário"
      Columns(8).DataField=   ""
      Columns(8).NumberFormat=   "###,##0.###0"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "CMNacional"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "CMIndexado"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "CodReduzido"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "slma_vl_CustoMedioNacional"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "slma_vl_CustoMedioIndexado"
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "CodReduzido"
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Status"
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "FLAG"
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   17
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).Size  =   217
      Splits(0).Size.vt=   2
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=17"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1561"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1482"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=8705"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(11)=   "Column(1).Width=11959"
      Splits(0)._ColumnProps(12)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._WidthInPix=11880"
      Splits(0)._ColumnProps(14)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=8704"
      Splits(0)._ColumnProps(16)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(17)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(18)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(19)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=1111"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=1032"
      Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=8705"
      Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
      Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(28)=   "Column(3).Width=2514"
      Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=2434"
      Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=8705"
      Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
      Splits(0)._ColumnProps(35)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(37)=   "Column(4).Width=1852"
      Splits(0)._ColumnProps(38)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(4)._WidthInPix=1773"
      Splits(0)._ColumnProps(40)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(41)=   "Column(4)._ColStyle=8705"
      Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=1693"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1614"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(49)=   "Column(5).FetchStyle=1"
      Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(51)=   "Column(6).Width=1217"
      Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=1138"
      Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=514"
      Splits(0)._ColumnProps(56)=   "Column(6).FetchStyle=1"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=1931"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=1852"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=514"
      Splits(0)._ColumnProps(63)=   "Column(7).FetchStyle=1"
      Splits(0)._ColumnProps(64)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(65)=   "Column(8).Width=873"
      Splits(0)._ColumnProps(66)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(8)._WidthInPix=794"
      Splits(0)._ColumnProps(68)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=8706"
      Splits(0)._ColumnProps(70)=   "Column(8).FetchStyle=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(8)._MinWidth=163440400"
      Splits(0)._ColumnProps(73)=   "Column(9).Width=1958"
      Splits(0)._ColumnProps(74)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(9)._WidthInPix=1879"
      Splits(0)._ColumnProps(76)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(77)=   "Column(9).AllowSizing=0"
      Splits(0)._ColumnProps(78)=   "Column(9)._ColStyle=516"
      Splits(0)._ColumnProps(79)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(80)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(81)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(82)=   "Column(9)._MinWidth=76117744"
      Splits(0)._ColumnProps(83)=   "Column(10).Width=1879"
      Splits(0)._ColumnProps(84)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(85)=   "Column(10)._WidthInPix=1799"
      Splits(0)._ColumnProps(86)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(87)=   "Column(10)._ColStyle=516"
      Splits(0)._ColumnProps(88)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(89)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(90)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(91)=   "Column(10)._MinWidth=76117744"
      Splits(0)._ColumnProps(92)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(93)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(95)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(97)=   "Column(11)._ColStyle=516"
      Splits(0)._ColumnProps(98)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(99)=   "Column(11).AllowFocus=0"
      Splits(0)._ColumnProps(100)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(101)=   "Column(11)._MinWidth=76117744"
      Splits(0)._ColumnProps(102)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(103)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(104)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(105)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(106)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(107)=   "Column(12)._ColStyle=516"
      Splits(0)._ColumnProps(108)=   "Column(12).Visible=0"
      Splits(0)._ColumnProps(109)=   "Column(12).AllowFocus=0"
      Splits(0)._ColumnProps(110)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(111)=   "Column(12)._MinWidth=76117744"
      Splits(0)._ColumnProps(112)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(113)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(114)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(115)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(116)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(117)=   "Column(13)._ColStyle=516"
      Splits(0)._ColumnProps(118)=   "Column(13).Visible=0"
      Splits(0)._ColumnProps(119)=   "Column(13).AllowFocus=0"
      Splits(0)._ColumnProps(120)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(121)=   "Column(13)._MinWidth=76117744"
      Splits(0)._ColumnProps(122)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(123)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(124)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(125)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(126)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(127)=   "Column(14)._ColStyle=516"
      Splits(0)._ColumnProps(128)=   "Column(14).Visible=0"
      Splits(0)._ColumnProps(129)=   "Column(14).AllowFocus=0"
      Splits(0)._ColumnProps(130)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(131)=   "Column(14)._MinWidth=76117744"
      Splits(0)._ColumnProps(132)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(133)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(134)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(135)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(136)=   "Column(15)._ColStyle=516"
      Splits(0)._ColumnProps(137)=   "Column(15).Visible=0"
      Splits(0)._ColumnProps(138)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(139)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(140)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(141)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(142)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(143)=   "Column(16)._ColStyle=516"
      Splits(0)._ColumnProps(144)=   "Column(16).Visible=0"
      Splits(0)._ColumnProps(145)=   "Column(16).Order=17"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=87,.alignment=2,.wraptext=-1,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=87,.alignment=0,.wraptext=-1,.locked=-1"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=70,.parent=87,.alignment=2,.locked=-1"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=78,.parent=87,.alignment=2,.wraptext=-1,.locked=-1"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=28,.parent=87,.alignment=2,.locked=-1"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=32,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=50,.parent=87,.alignment=1,.locked=0"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=47,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=48,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=49,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=110,.parent=87,.alignment=1,.locked=-1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=107,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=108,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=109,.parent=91"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=58,.parent=87"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=88"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=89"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=91"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=82,.parent=87"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=88"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=89"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=91"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=102,.parent=87"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=99,.parent=88"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=100,.parent=89"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=101,.parent=91"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=16,.parent=87"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=13,.parent=88"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=14,.parent=89"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=15,.parent=91"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=74,.parent=87"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=71,.parent=88"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=72,.parent=89"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=73,.parent=91"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=106,.parent=87"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=103,.parent=88"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=104,.parent=89"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=105,.parent=91"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=20,.parent=87"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=17,.parent=88"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=18,.parent=89"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=19,.parent=91"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=24,.parent=87"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=21,.parent=88"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=22,.parent=89"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=23,.parent=91"
      _StyleDefs(104) =   "Named:id=33:Normal"
      _StyleDefs(105) =   ":id=33,.parent=0"
      _StyleDefs(106) =   "Named:id=34:Heading"
      _StyleDefs(107) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(108) =   ":id=34,.wraptext=-1"
      _StyleDefs(109) =   "Named:id=35:Footing"
      _StyleDefs(110) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(111) =   "Named:id=36:Selected"
      _StyleDefs(112) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(113) =   "Named:id=37:Caption"
      _StyleDefs(114) =   ":id=37,.parent=34,.alignment=2,.locked=0"
      _StyleDefs(115) =   "Named:id=38:HighlightRow"
      _StyleDefs(116) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(117) =   "Named:id=39:EvenRow"
      _StyleDefs(118) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(119) =   "Named:id=40:OddRow"
      _StyleDefs(120) =   ":id=40,.parent=33"
      _StyleDefs(121) =   "Named:id=41:RecordSelector"
      _StyleDefs(122) =   ":id=41,.parent=34"
      _StyleDefs(123) =   "Named:id=42:FilterBar"
      _StyleDefs(124) =   ":id=42,.parent=33"
   End
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1530
      TabIndex        =   14
      Top             =   3480
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Material:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1200
      TabIndex        =   13
      Top             =   3135
      Width           =   1275
   End
End
Attribute VB_Name = "TelaInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFL_LINHA                       As Long             'ARMAZENA LINHA CORRETE
Dim XFB_EDITALINHA                  As Boolean          'SITUAÇÃO DO TDBGRID
Dim errLoop                         As ADODB.Error
Dim StrError                        As String
Dim XFD_DTINVENTARIO                As Date             'Data do Inventário, para não ter que redigitar em todos os registros
Dim XFB_NOVOINVENTARIO              As Boolean          'Controla se o botão NOVO INVENTÁRIO foi digitado
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ                     As Boolean

Dim FRM_CONTFIL                     As Integer      ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM                       As String       ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG                As String       ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR                     As String       ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG                  As String       ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL                 As String       ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL             As Integer      ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO                  As Boolean      ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM                As Integer      ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID                     As Long         ' Quantidade de registros da tabela
Dim FRM_FILTROU                     As Boolean      ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS()                    As Integer      ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS()                   As String       ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES                 As Boolean      'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR                    As String       'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM                     As String       'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO                    As String       'Atualizar o SQL Ativo após modificações de filtro e ordem
Dim XFL_ALMOXARIFADO                As Long         'CODIGO DO ALMOXARIFADO ATIVO
Dim VFX_ITENS                       As New XArray   'ARMAZENA OS ITENS DO INVENTÁRIO '05/01/09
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
        XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_PCR
        XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & "'"
        xLocalDescricao = "Material"
        subCarregaDadosNV Adodc1, "", "mate_tx_NomeGenerico", "", XGT_SQL
        CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
        CboAlmoxarifado.ListField = "cere_Tx_Descricao"
        SubHabilitaBotoes
        filtra_especial = True
        subTelaValoresGlobais "G"
        PRIMEIRAVEZ = True
        Screen.MousePointer = vbDefault
    End If
End Sub
Private Sub cboLocalizar_Change()

  If CboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
  End If

End Sub
Private Sub CmdAjuste_Click()
'VARIAVEIS
    Dim XLT_ALMOX       As String           'codigo do almoxarifado
    Dim VLX_ENTRADA     As New XArrayDB     'array de entrada
    Dim VLX_SAIDA       As New XArrayDB     'array de saida
    Dim VLX_MATERIAL    As New XArrayDB     'array dos materiais
    Dim XLI_LINHA       As Integer          'linha
    Dim XLF_SALDON      As Double           'saldo normal
    Dim XLF_SALDOD      As Double           'saldo doado
    Dim XLF_SALDOC      As Double           'saldo consignado
    Dim XLI_MATERIAL    As Integer          'indice do material
    Dim XLO_MOVIMENTO   As ADODB.Recordset  'query dos movimento
    Dim XLO_ITENS       As ADODB.Recordset  'query dos iten
    Dim XLD_DATA        As Date             'data
    Dim XLL_CDENTRADA   As Long             'cod entrada
    Dim XLF_VLENTRADA   As Double           'vl entrada
    Dim XLL_CDSAIDA     As Long             'cod saida
    Dim XLF_VLSAIDA     As Double           'vl saida
    Dim XLB_ENTROU      As Boolean          'Identifica se existe inventário a ajustar
    Dim XLT_NUMREQ      As String
    Dim XLB_CONTABILIZA As Boolean
    Dim XLD_DATAINVENTARIO As Date 'Pega a data do inventário
    
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona() Then
            Exit Sub
        End If
    End If
        
    If MsgBox("Confirma a realização do Ajuste de Inventário baseado na planilha digitada acima ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
        Exit Sub
     
    End If
    
    'INICIALIZAÇÃO
    
    XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_PCR
    XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & "'"
    xLocalDescricao = "Material"
    subCarregaDadosNV Adodc1, "", "mate_tx_NomeGenerico", "", XGT_SQL

    VLX_ENTRADA.ReDim 0, 0, 0, 14
    VLX_ENTRADA.Clear
    VLX_SAIDA.ReDim 0, 0, 0, 14
    VLX_SAIDA.Clear
    VLX_MATERIAL.ReDim 0, 0, 0, 14
    VLX_MATERIAL.Clear
    
    XLT_ALMOX = DatAlmoxarifado.Recordset!cere_cd_PCR
    XGT_CODALMOXARIFADO = XLT_ALMOX '12/01/09 - Patrícia
    
    Screen.MousePointer = vbHourglass
    XLB_ENTROU = False
    TDBGrid1.MoveFirst
    Conexao.BeginTrans
    Do While Not TDBGrid1.EOF
        'Na abertura do, o valor do status está sendo setado com o mesmo valor do
        'FLAG para compatibilizar BD com GRID, por isso aqui deve permitir ajustar
        'todas as pendências de ajuste até aquele momento no BD, para os registros selecionados
        If IsDate(TDBGrid1.Columns("Data do Inventário")) And CDbl(TDBGrid1.Columns("Valor Unitário")) > 0 And (TDBGrid1.Columns("Status") = "A" Or TDBGrid1.Columns("FLAG") = "N") Then  'Alteração em 07/01/09 - Patrícia. Linha de código anterior:If IsDate(TDBGrid1.Columns("Data do Inventário")) And CDbl(TDBGrid1.Columns("Valor Unitário")) > 0 And (TDBGrid1.Columns("Status") = "A" Or TDBGrid1.Columns("Status") = "N") Then
            
            'Pega data do inventário para mandar na subcontabiliza
            XLD_DATAINVENTARIO = FunNulo(TDBGrid1.Columns("Data do Inventário"))
            
            'verifica saldo
            XLB_ENTROU = True
            XLF_SALDON = 0
            XLF_SALDOD = 0
            XLF_SALDOC = 0
            XLF_SALDON = CDbl(Trim(TDBGrid1.Columns("Saldo Comprado"))) - _
                FunSaldoData(XLT_ALMOX, FunNulo(TDBGrid1.Columns("CodReduzido")), _
                "N", TDBGrid1.Columns("Data do Inventário"))
            XLF_SALDOD = CDbl(Trim(TDBGrid1.Columns("Saldo Doado"))) - _
                FunSaldoData(XLT_ALMOX, FunNulo(TDBGrid1.Columns("CodReduzido")), _
                "D", TDBGrid1.Columns("Data do Inventário"))
            XLF_SALDOC = CDbl(Trim(TDBGrid1.Columns("Saldo Consignado"))) - _
                FunSaldoData(XLT_ALMOX, FunNulo(TDBGrid1.Columns("CodReduzido")), _
                "C", TDBGrid1.Columns("Data do Inventário"))
            'LISTA DE MATERIAIS
            For XGI_INDICE = 0 To 2
                If VLX_MATERIAL(0, 9) = Empty Then
                    XLI_MATERIAL = 0
                Else
                    VLX_MATERIAL.Insert 1, VLX_MATERIAL.UpperBound(1) + 1
                    XLI_MATERIAL = VLX_MATERIAL.UpperBound(1)
                End If
                VLX_MATERIAL(XLI_MATERIAL, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))               'codigo do material
                If XGI_INDICE = 0 Then
                    VLX_MATERIAL(XLI_MATERIAL, 14) = "N"
                ElseIf XGI_INDICE = 1 Then
                    VLX_MATERIAL(XLI_MATERIAL, 14) = "D"
                ElseIf XGI_INDICE = 2 Then
                    VLX_MATERIAL(XLI_MATERIAL, 14) = "C"
                End If
            Next
    
            'Comprado
            If XLF_SALDON > 0 Then
                If VLX_ENTRADA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_ENTRADA.Insert 1, VLX_ENTRADA.UpperBound(1) + 1
                    XGI_INDICE = VLX_ENTRADA.UpperBound(1)
                End If
                VLX_ENTRADA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_ENTRADA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))               'codigo do material
                VLX_ENTRADA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))                'unidade controle
                VLX_ENTRADA(XGI_INDICE, 4) = Abs(XLF_SALDON)                                        'quantidade
                VLX_ENTRADA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))         'valor unitário
                VLX_ENTRADA(XGI_INDICE, 14) = "N"                                                   'natureza do material
                
            ElseIf XLF_SALDON < 0 Then
                If VLX_SAIDA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_SAIDA.Insert 1, VLX_SAIDA.UpperBound(1) + 1
                    XGI_INDICE = VLX_SAIDA.UpperBound(1)
                End If
                VLX_SAIDA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_SAIDA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))             'codigo do material
                VLX_SAIDA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))              'unidade controle
                VLX_SAIDA(XGI_INDICE, 4) = Abs(XLF_SALDON)                                      'quantidade
                VLX_SAIDA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))       'valor unitário
                VLX_SAIDA(XGI_INDICE, 14) = "N"                                                 'natureza do material
            End If
            
            'DOAÇÃO
            If XLF_SALDOD > 0 Then
                If VLX_ENTRADA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_ENTRADA.Insert 1, VLX_ENTRADA.UpperBound(1) + 1
                    XGI_INDICE = VLX_ENTRADA.UpperBound(1)
                End If
                VLX_ENTRADA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_ENTRADA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))               'codigo do material
                VLX_ENTRADA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))                'unidade controle
                VLX_ENTRADA(XGI_INDICE, 4) = Abs(XLF_SALDOD)                                        'quantidade
                VLX_ENTRADA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))         'valor unitário
                VLX_ENTRADA(XGI_INDICE, 14) = "D"                                                   'natureza do material
            ElseIf XLF_SALDOD < 0 Then
                If VLX_SAIDA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_SAIDA.Insert 1, VLX_SAIDA.UpperBound(1) + 1
                    XGI_INDICE = VLX_SAIDA.UpperBound(1)
                End If
                VLX_SAIDA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_SAIDA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))             'codigo do material
                VLX_SAIDA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))              'unidade controle
                VLX_SAIDA(XGI_INDICE, 4) = Abs(XLF_SALDOD)                                      'quantidade
                VLX_SAIDA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))       'valor unitário
                VLX_SAIDA(XGI_INDICE, 14) = "D"                                                 'natureza do material
            End If
    
            'CONSIGNADO
            If XLF_SALDOC > 0 Then
                If VLX_ENTRADA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_ENTRADA.Insert 1, VLX_ENTRADA.UpperBound(1) + 1
                    XGI_INDICE = VLX_ENTRADA.UpperBound(1)
                End If
                VLX_ENTRADA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_ENTRADA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))               'codigo do material
                VLX_ENTRADA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))                'unidade controle
                VLX_ENTRADA(XGI_INDICE, 4) = Abs(XLF_SALDOC)                                        'quantidade
                VLX_ENTRADA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))         'valor unitário
                VLX_ENTRADA(XGI_INDICE, 14) = "C"                                                   'natureza do material
            ElseIf XLF_SALDOC < 0 Then
                If VLX_SAIDA(0, 9) = Empty Then
                    XGI_INDICE = 0
                Else
                    VLX_SAIDA.Insert 1, VLX_SAIDA.UpperBound(1) + 1
                    XGI_INDICE = VLX_SAIDA.UpperBound(1)
                End If
                VLX_SAIDA(XGI_INDICE, 0) = FunNulo(TDBGrid1.Columns("Data do Inventário"))        'data do inventário
                VLX_SAIDA(XGI_INDICE, 9) = FunNulo(TDBGrid1.Columns("CodReduzido"))             'codigo do material
                VLX_SAIDA(XGI_INDICE, 3) = FunNulo(TDBGrid1.Columns("Un. Contr."))              'unidade controle
                VLX_SAIDA(XGI_INDICE, 4) = Abs(XLF_SALDOC)                                      'quantidade
                VLX_SAIDA(XGI_INDICE, 5) = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))       'valor unitário
                VLX_SAIDA(XGI_INDICE, 14) = "C"                                                 'natureza do material
            End If
        End If
        TDBGrid1.MoveNext
    Loop
    
    If XLB_ENTROU Then
        'GRAVA ENTRADA CASO HAJA
        If VLX_ENTRADA(0, 9) <> Empty Then
            'ABRE ENTRADA DE MATERIAIS
            XGT_SQL = "SELECT * FROM EntradaMateriais"
            SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Dinamico
            'ABRE ITENS DE ENTRADA
            XGT_SQL = "SELECT * FROM ItensEntrada"
            SubQOpenRecordset XLO_ITENS, XGT_SQL, Dinamico
            'ordena as entrada por data
            VLX_ENTRADA.QuickSort 0, VLX_ENTRADA.UpperBound(1), 0, XORDER_ASCEND, XTYPE_DATE
            XLD_DATA = "01/01/1901"
            For XGI_INDICE = 0 To VLX_ENTRADA.UpperBound(1)
                XLB_CONTABILIZA = False
                If XLD_DATA <> VLX_ENTRADA(XGI_INDICE, 0) Then
                    XLO_MOVIMENTO.AddNew
                    XLO_MOVIMENTO!enma_dt_Entrada = FunNulo(VLX_ENTRADA(XGI_INDICE, 0))
                    XLO_MOVIMENTO!cere_cd_PcrEntrada = XLT_ALMOX
                    XLO_MOVIMENTO!cere_cd_PcrSaida = XLT_ALMOX
                    XLO_MOVIMENTO!enma_vl_ValorMercadoria = 0
                    XLO_MOVIMENTO!enma_vl_Frete = 0
                    XLO_MOVIMENTO!enma_vl_Seguro = 0
                    XLO_MOVIMENTO!enma_vl_OutrasDespesas = 0
                    XLO_MOVIMENTO!enma_vl_Desconto = 0
                    XLO_MOVIMENTO!enma_vl_Ipi = 0
                    XLO_MOVIMENTO!enma_vl_BaseIcms = 0
                    XLO_MOVIMENTO!enma_vl_Icms = 0
                    XLO_MOVIMENTO!enma_cd_NaturezaDocumento = "0"
                    XLO_MOVIMENTO!func_cd_operador = func_cd_operador
                    XLO_MOVIMENTO!enma_tx_PossuiAF = "N"
                    XLO_MOVIMENTO!enma_tx_FreteFob = "N"
                    XLO_MOVIMENTO!enma_tx_AplicacaoDireta = "N"
                    XLO_MOVIMENTO.Update
                    XLL_CDENTRADA = XLO_MOVIMENTO!enma_nr_Ordem
                    XLT_NUMREQ = Format(XLL_CDENTRADA, "0000000") & "/" & Format(VLX_ENTRADA(XGI_INDICE, 0), "YY")
                    XGT_SQL = "UPDATE EntradaMateriais " & _
                                 "SET enma_nr_NotaFiscal='" & XLT_NUMREQ & "'" & _
                                " WHERE enma_nr_Ordem=" & XLL_CDENTRADA
                    Conexao.Execute XGT_SQL
                    XLD_DATA = VLX_ENTRADA(XGI_INDICE, 0)
                    XLB_CONTABILIZA = True
                    XLF_VLENTRADA = 0
                End If
    
                'GRAVA ITENS DA ENTRADA
                XLO_ITENS.Filter = "enma_nr_Ordem=" & XLL_CDENTRADA & _
                                   " AND mate_cd_Reduzido=" & VLX_ENTRADA(XGI_INDICE, 9) & _
                                   " AND iten_cd_NaturezaItem='" & VLX_ENTRADA(XGI_INDICE, 14) & "'"
                If XLO_ITENS.EOF Then
                    XLO_ITENS.AddNew
                    XLO_ITENS!enma_nr_Ordem = XLL_CDENTRADA
                    XLO_ITENS!mate_cd_Reduzido = VLX_ENTRADA(XGI_INDICE, 9)
                    XLO_ITENS!unfo_cd_UnidadeFornecimento = VLX_ENTRADA(XGI_INDICE, 3)
                    XLO_ITENS!iten_vl_Unitarioitem = CDbl(VLX_ENTRADA(XGI_INDICE, 5))
                    XLO_ITENS!iten_vl_QuantItem = CDbl(VLX_ENTRADA(XGI_INDICE, 4))
                    XLO_ITENS!iten_cd_NaturezaItem = VLX_ENTRADA(XGI_INDICE, 14)
                    XLO_ITENS!iten_dt_Movimento = FunNulo(XLD_DATA)
                    XLO_ITENS.Update
                    'ATUALIZA VALOR DO DOCUMENTO
                    XLF_VLENTRADA = XLF_VLENTRADA + _
                              (XLO_ITENS!iten_vl_Unitarioitem * XLO_ITENS!iten_vl_QuantItem)
                    XGT_SQL = "UPDATE EntradaMateriais SET enma_vl_ValorMercadoria = " & _
                              FunTrataFloat(XLF_VLENTRADA) & " WHERE enma_nr_Ordem=" & XLL_CDENTRADA
                    Conexao.Execute XGT_SQL
                End If
                If XLB_CONTABILIZA Then
                    Call SubContabilizaInventario("E", _
                                        XLL_CDENTRADA, _
                                        XLT_ALMOX, _
                                        XLT_NUMREQ, _
                                        FunNulo(VLX_ENTRADA(XGI_INDICE, 0)))
                End If
            Next
            XLO_ITENS.Close
            XLO_MOVIMENTO.Close
        End If
        'GRAVA SAIDA CASO HAJA
        If VLX_SAIDA(0, 9) <> Empty Then
            'ABRE SAIDA
            XGT_SQL = "SELECT * FROM SaidaMateriais "
            SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Dinamico
    
            'ABRE ITENS DA SAIDA
'            XGT_SQL = "SELECT * FROM ItensSaida"
'            SubQOpenRecordset XLO_ITENS, XGT_SQL, Dinamico
            'ordena as entrada por data
            VLX_SAIDA.QuickSort 0, VLX_SAIDA.UpperBound(1), 0, XORDER_ASCEND, XTYPE_DATE
            XLD_DATA = "01/01/1901"
            For XGI_INDICE = 0 To VLX_SAIDA.UpperBound(1)
                XLB_CONTABILIZA = False
                If XLD_DATA <> VLX_SAIDA(XGI_INDICE, 0) Then
                    XLO_MOVIMENTO.AddNew
                    XLO_MOVIMENTO!sama_dt_Saida = FunNulo(VLX_SAIDA(XGI_INDICE, 0))
                    XLO_MOVIMENTO!cere_cd_PcrOrigem = XLT_ALMOX
                    XLO_MOVIMENTO!cere_cd_PcrDestino = XLT_ALMOX
                    XLO_MOVIMENTO!sama_cd_NaturezaDocumento = "0"
                    XLO_MOVIMENTO!func_cd_operador = func_cd_operador
                    XLO_MOVIMENTO.Update
                    XLL_CDSAIDA = XLO_MOVIMENTO!sama_nr_Ordem
                    XLT_NUMREQ = Format(XLL_CDSAIDA, "0000000/") & Format(VLX_SAIDA(XGI_INDICE, 0), "YY")
                    XGT_SQL = "UPDATE SaidaMateriais " & _
                                "SET sama_nr_NotaFiscal='" & XLT_NUMREQ & "' " & _
                                "WHERE sama_nr_Ordem=" & XLL_CDSAIDA
                    Conexao.Execute XGT_SQL
                    XLD_DATA = VLX_SAIDA(XGI_INDICE, 0)
                    XLB_CONTABILIZA = True
                    XLF_VLSAIDA = 0
                End If
    
                'GRAVA ITEM DE SAIDA
                'ABRE ITENS DA SAIDA
                XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem=" & XLL_CDSAIDA & " AND mate_cd_Reduzido=" & VLX_SAIDA(XGI_INDICE, 9) & " AND itsa_cd_NaturezaItem='" & VLX_SAIDA(XGI_INDICE, 14) & "'"
                
                SubQOpenRecordset XLO_ITENS, XGT_SQL, Dinamico
'                XLO_ITENS.Filter = "sama_nr_Ordem=" & XLL_CDSAIDA & _
'                                   " AND mate_cd_Reduzido=" & VLX_SAIDA(XGI_INDICE, 9) & " AND itsa_cd_NaturezaItem='" & VLX_SAIDA(XGI_INDICE, 14) & "'"
                If XLO_ITENS.EOF Then
                    XLO_ITENS.AddNew
                    XLO_ITENS!sama_nr_Ordem = XLL_CDSAIDA
                    XLO_ITENS!mate_cd_Reduzido = VLX_SAIDA(XGI_INDICE, 9)
                    XLO_ITENS!unfo_cd_UnidadeFornecimento = VLX_SAIDA(XGI_INDICE, 3)
                    XLO_ITENS!itsa_vl_Unitario = VLX_SAIDA(XGI_INDICE, 5)
                    XLO_ITENS!itsa_vl_QuantSaida = VLX_SAIDA(XGI_INDICE, 4)
                    XLO_ITENS!itsa_vl_CustoIndexador = VLX_SAIDA(XGI_INDICE, 5) / _
                                                                 FunCotacaoMoedaPadrao(FunNuloData(VLX_SAIDA(XGI_INDICE, 0), NomeSgbd), _
                                                                 False)
                    XLO_ITENS!itsa_cd_NaturezaItem = VLX_SAIDA(XGI_INDICE, 14)
                    XLO_ITENS!itsa_dt_Movimento = FunNulo(XLD_DATA)
                    XLO_ITENS.Update
                    'ATUALIZA VALOR DO DOCUMENTO
                    XLF_VLSAIDA = XLF_VLSAIDA + _
                        (XLO_ITENS!itsa_vl_Unitario * XLO_ITENS!itsa_vl_QuantSaida)
                    XGT_SQL = "UPDATE SaidaMateriais SET sama_vl_TotalSaida=" & Str(XLF_VLSAIDA) & _
                    " WHERE sama_nr_Ordem=" & XLL_CDSAIDA
                    Conexao.Execute XGT_SQL
                End If
                If XLB_CONTABILIZA Then
                    Call SubContabilizaInventario("S", _
                                        XLL_CDSAIDA, _
                                        XLT_ALMOX, _
                                        XLT_NUMREQ, _
                                        FunNulo(VLX_SAIDA(XGI_INDICE, 0)))
                End If
            Next
            XLO_ITENS.Close
            XLO_MOVIMENTO.Close
        End If
        
        'ATUALIZA SALDO E CUSTO MEDIO
        
        If VLX_ENTRADA(0, 9) <> Empty Or VLX_SAIDA(0, 9) <> Empty Then
            SubSaldoCMTotal VLX_MATERIAL, False, XLD_DATAINVENTARIO
        End If
        
        'GRAVA INVENTARIO
        TDBGrid1.MoveFirst
'        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & XLT_ALMOX & "'"
'        SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Dinamico
        Do While Not TDBGrid1.EOF
            'seleciona a linha
            If IsDate(TDBGrid1.Columns("Data do Inventário")) And CDbl(TDBGrid1.Columns("Valor Unitário")) > 0 And (TDBGrid1.Columns("Status") = "A" Or TDBGrid1.Columns("FLAG") = "N") Then 'Alteração em 07/02/08 - Patrícia. Linha de código anterior:If IsDate(TDBGrid1.Columns("Data do Inventário")) And CDbl(TDBGrid1.Columns("Valor Unitário")) > 0 And (TDBGrid1.Columns("Status") = "A" Or TDBGrid1.Columns("Status") = "N") Then
                XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & XLT_ALMOX & "' AND mate_cd_reduzido=" & FunNulo(TDBGrid1.Columns("CodReduzido"))
                SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Dinamico
'                XLO_MOVIMENTO.Filter = "mate_cd_reduzido=" & FunNulo(TDBGrid1.Columns("CodReduzido"))
                XLO_MOVIMENTO!slma_dt_Inventario = FunNulo(TDBGrid1.Columns("Data do Inventário"))
                XLO_MOVIMENTO!slma_vl_InventarioNormal = FunNuloVal(TDBGrid1.Columns("Saldo Comprado"))
                XLO_MOVIMENTO!slma_vl_InventarioDoacao = FunNuloVal(TDBGrid1.Columns("Saldo Doado"))
                XLO_MOVIMENTO!slma_vl_InventarioConsignacao = FunNuloVal(TDBGrid1.Columns("Saldo Consignado"))
                If CDbl(XLO_MOVIMENTO!slma_vl_CustoMedioNacional) = 0 Then
                    XLO_MOVIMENTO!slma_vl_CustoMedioNacional = FunNuloVal(TDBGrid1.Columns("Valor Unitário"))
                End If
                If CDbl(XLO_MOVIMENTO!slma_vl_CustoMedioIndexado) = 0 Then
                    XLO_MOVIMENTO!slma_vl_CustoMedioIndexado = FunNuloVal(TDBGrid1.Columns("Valor Unitário")) / _
                                                                         FunCotacaoMoedaPadrao(FunNuloData(TDBGrid1.Columns("Data do Inventário"), NomeSgbd), _
                                                                         False)
                End If
                XLO_MOVIMENTO!slma_tx_FlagAjusteInventario = "S"
                XLO_MOVIMENTO.Update
                TDBGrid1.Columns("Status").DataField = "" '07/01/09 - Patrícia
                TDBGrid1.Columns("Status") = "G" 'Alteração em 07/01/09 - Patrícia. Linha de código anterior: TDBGrid1.Columns("Status") = "G"
                TDBGrid1.Columns("FLAG").DataField = ""
                TDBGrid1.Columns("FLAG") = "S"
            End If
            TDBGrid1.MoveNext
            TDBGrid1.Columns("Status").DataField = "slma_bl_inventario" '07/01/09 - Patrícia
            TDBGrid1.Columns("FLAG").DataField = "slma_tx_FlagAjusteInventario"
        Loop
        XLO_MOVIMENTO.Close
    End If
    
    Conexao.CommitTrans
    XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr='6' "
    subCarregaDadosNV Adodc1, "", "mate_tx_NomeGenerico", "", XGT_SQL 'linha de código inserida em 07/01/09 - Patrícia

    TDBGrid1.MoveFirst
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    'Setar a variável para não refazer o inventário
    XFB_NOVOINVENTARIO = False
    MsgBox "Ajustes Realizados.", vbInformation, "ATENÇÃO"
    Screen.MousePointer = vbDefault
    
End Sub
Function funProvisiona() As Boolean
    Dim XLB_PROVISIONA  As Boolean
    Dim XLT_MENS        As String
    Dim XLV_POSICAO     As Variant
    
    XLB_PROVISIONA = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        XLV_POSICAO = TDBGrid1.Bookmark
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            'If TDBGrid1.Columns("Data do Inventário") <> "" Then
            If IsDate(TDBGrid1.Columns("Data do Inventário")) And CDbl(TDBGrid1.Columns("Valor Unitário")) > 0 And (TDBGrid1.Columns("Status") = "A" Or TDBGrid1.Columns("Status") = "N") Then
                If funMesFechado(TDBGrid1.Columns("Data do Inventário")) <> "A" Then
                    XLT_MENS = "Não é possível efetivar inventário nesta data, pois o mês contábil já foi fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade."
                    MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
                    XLB_PROVISIONA = False
                End If
            End If
            TDBGrid1.MoveNext
        Loop
        TDBGrid1.Bookmark = XLV_POSICAO
    End If
    
    funProvisiona = XLB_PROVISIONA
End Function
Private Sub CmdDesfazer_Click()
    If XFB_NOVOINVENTARIO = True Or TDBGrid1.Columns("Status") = "M" Then
        TDBGrid1.Columns("Saldo Comprado") = FunFormtCasaDesc("0", 0)
        TDBGrid1.Columns("Saldo Doado") = FunFormtCasaDesc("0", 0)
        TDBGrid1.Columns("Saldo Consignado") = FunFormtCasaDesc("0", 0)
        TDBGrid1.Columns("Data do Inventário") = Null
        TDBGrid1.Columns("Status") = "D"
        TDBGrid1.Update
    Else
        'Seria usada a rotina abaixo se tivesse que buscar o valor original
        Dim XLO_MOVIMENTO As Object
    
        XGT_SQL = "SELECT * FROM ConsESTInventario " & _
                  "WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & "' AND " & _
                  "      mate_cd_reduzido = " & TDBGrid1.Columns("CodReduzido")
        SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Estatico
        If Not XLO_MOVIMENTO.EOF Then
            'seleciona a linha
'            TDBGrid1.Columns("Código Reduzido") = XLO_MOVIMENTO!CodigoReduzido
'            TDBGrid1.Columns("Material") = XLO_MOVIMENTO!mate_tx_NomeGenerico
'            TDBGrid1.Columns("Un. Contr.") = XLO_MOVIMENTO!UnPadrao
'            TDBGrid1.Columns("Código Estoque") = XLO_MOVIMENTO!CodEstoque
            If IsNull(XLO_MOVIMENTO!slma_dt_Inventario) Then
                TDBGrid1.Columns("Data do Inventário") = Null
            Else
                TDBGrid1.Columns("Data do Inventário") = XLO_MOVIMENTO!slma_dt_Inventario
            End If
            TDBGrid1.Columns("Saldo Comprado") = XLO_MOVIMENTO!slma_vl_InventarioNormal
            TDBGrid1.Columns("Saldo Doado") = XLO_MOVIMENTO!slma_vl_InventarioDoacao
            TDBGrid1.Columns("Saldo Consignado") = XLO_MOVIMENTO!slma_vl_InventarioConsignacao
            TDBGrid1.Columns("Valor Unitário") = XLO_MOVIMENTO!VlUnitario
            TDBGrid1.Columns("CMNacional") = XLO_MOVIMENTO!slma_vl_CustoMedioNacional
            TDBGrid1.Columns("CMIndexado") = XLO_MOVIMENTO!slma_vl_CustoMedioIndexado
            'CodReduzido
'            TDBGrid1.Columns(11) = XLO_MOVIMENTO!mate_cd_Reduzido
            TDBGrid1.Columns("slma_vl_CustoMedioNacional") = XLO_MOVIMENTO!slma_vl_CustoMedioNacional
            TDBGrid1.Columns("slma_vl_CustoMedioIndexado") = XLO_MOVIMENTO!slma_vl_CustoMedioIndexado
            'CodReduzido
'            TDBGrid1.Columns(14) = XLO_MOVIMENTO!mate_cd_Reduzido
            TDBGrid1.Columns("Status") = "D"
            TDBGrid1.Columns("FLAG") = XLO_MOVIMENTO!slma_tx_FlagAjusteInventario
        End If
        XLO_MOVIMENTO.Close
    End If
End Sub
Private Sub CmdGravar_Click()
'VARIAVEIS
    Dim XLT_ALMOX       As String           'codigo do almoxarifado
    Dim XLO_MOVIMENTO   As ADODB.Recordset  'query dos movimento
        
    If MsgBox("O levantamento físico existente será sobreposto. Confirma gravação do levantamento físico digitado neste inventário ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "ATENÇÃO") = vbNo Then
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    XLT_ALMOX = DatAlmoxarifado.Recordset!cere_cd_PCR
    
    'GRAVA INVENTARIO
    TDBGrid2.MoveFirst
    XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr='" & XLT_ALMOX & "'"
    'XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & XLT_ALMOX & "'"
    SubQOpenRecordset XLO_MOVIMENTO, XGT_SQL, Dinamico
    Conexao.BeginTrans
    Do While Not TDBGrid2.EOF
        'seleciona a linha
        If TDBGrid2.Columns("Status") = "A" Then
            XLO_MOVIMENTO.Filter = "mate_cd_reduzido=" & FunNulo(TDBGrid2.Columns("CodReduzido"))
            XLO_MOVIMENTO!slma_dt_Inventario = FunNulo(TDBGrid2.Columns("Data do Inventário"))
            XLO_MOVIMENTO!slma_vl_InventarioNormal = FunNuloVal(TDBGrid2.Columns("Saldo Comprado"))
            XLO_MOVIMENTO!slma_vl_InventarioDoacao = FunNuloVal(TDBGrid2.Columns("Saldo Doado"))
            XLO_MOVIMENTO!slma_vl_InventarioConsignacao = FunNuloVal(TDBGrid2.Columns("Saldo Consignado"))
            If FunNuloVal(XLO_MOVIMENTO!slma_vl_CustoMedioNacional) = 0 Then
                XLO_MOVIMENTO!slma_vl_CustoMedioNacional = FunNuloVal(TDBGrid2.Columns("Valor Unitário"))
            End If
            If FunNuloVal(XLO_MOVIMENTO!slma_vl_CustoMedioIndexado) = 0 Then
                XLO_MOVIMENTO!slma_vl_CustoMedioIndexado = FunNuloVal(TDBGrid2.Columns("Valor Unitário")) / _
                                                                     FunCotacaoMoedaPadrao(FunNuloData(TDBGrid2.Columns("Data do Inventário"), NomeSgbd), _
                                                                     False)
            End If
            XLO_MOVIMENTO!slma_tx_FlagAjusteInventario = "N" 'Alteração em 07/01/09 - Patrícia - Linhade código anterior:XLO_MOVIMENTO!slma_tx_flagAjusteInventario = "N"
            XLO_MOVIMENTO.Update
        End If
        TDBGrid2.MoveNext
    Loop
    XLO_MOVIMENTO.Close
    Set XLO_MOVIMENTO = Nothing 'linha de código inserida em 16/01/09 - Patrícia
    Conexao.CommitTrans
    XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr='" & XLT_ALMOX & "'"
    subCarregaDadosNV Adodc1, "", "mate_tx_NomeGenerico", "", XGT_SQL 'linha de código inserida em 07/01/09 - Patrícia

    TDBGrid1.Visible = False
    TDBGrid1.Visible = True
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    TDBGrid1.MoveFirst
    'Setar a variável para não refazer o inventário
    'XFB_NOVOINVENTARIO = False
    'MsgBox "Ajustes Realizados.", vbInformation, "ATENÇÃO"
    Screen.MousePointer = vbDefault
End Sub
'impressão da listagem
Private Sub cmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem do Inventário")
    SubHabilitaBotoes
End Sub
Private Sub CmdLimpaInventario_Click()
    Dim XLB_FILTRA As Boolean
    Dim XLO_ITENS As New ADODB.Recordset
    Dim XLL_X As Integer
    Dim XLT_ALMOX As String ' Declaração em 15/01/09 - Patrícia
    XLB_FILTRA = True
    
    XLT_ALMOX = DatAlmoxarifado.Recordset!cere_cd_PCR 'linha de código inserida em 15/01/09 - Patrícia
    
    If XFD_DTINVENTARIO <> CVDate("01/01/1800") Then
        If MsgBox("A Tabela de Inventário será reformulada e limpa, os dados preenchidos serão perdidos. Deseja continuar ?", vbYesNo + vbQuestion + _
                   vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
            XLB_FILTRA = False
        Else
            XFD_DTINVENTARIO = CVDate("01/01/1800")
        End If
    End If
    If XLB_FILTRA Then
        XFB_NOVOINVENTARIO = True
        Screen.MousePointer = vbHourglass
        TDBGrid1.Enabled = False
        
    End If
    '    subrecarregadados Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
                'If XInserir = "I" Then
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid2.Columns.Count - 1
    VFX_ITENS.Clear
    TDBGrid2.Array = VFX_ITENS
    XGT_SQL = "SELECT * FROM ConsESTInventario WHERE cere_cd_Pcr= " & XLT_ALMOX & " ORDER BY mate_tx_NomeGenerico" ' Linha de código alterada em 15/01/09 - Patrícia.
    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
    XLO_ITENS.MoveFirst

    Do While Not XLO_ITENS.EOF
        If VFX_ITENS.UpperBound(1) <> 0 Or VFX_ITENS(0, 0) <> Empty Then
            VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
        End If
        XLL_X = VFX_ITENS.UpperBound(1)
        subSetaVal VFX_ITENS, XLL_X, 0, XLO_ITENS!CodigoReduzido
        subSetaVal VFX_ITENS, XLL_X, 1, XLO_ITENS!mate_tx_NomeGenerico
        subSetaVal VFX_ITENS, XLL_X, 2, XLO_ITENS!UnPadrao
        subSetaVal VFX_ITENS, XLL_X, 3, XLO_ITENS!CodEstoque
        subSetaVal VFX_ITENS, XLL_X, 4, FunNulo(XLO_ITENS!slma_dt_Inventario) 'Alteração em 13/01/09 - Patrícia. Linha de código anterior: subSetaVal VFX_ITENS, XLL_X, 4, ""
        subSetaVal VFX_ITENS, XLL_X, 5, XLO_ITENS!slma_vl_InventarioNormal 'FunFormtCasaDesc("0", 0)
        subSetaVal VFX_ITENS, XLL_X, 6, XLO_ITENS!slma_vl_InventarioDoacao 'FunFormtCasaDesc("0", 0)
        subSetaVal VFX_ITENS, XLL_X, 7, XLO_ITENS!slma_vl_InventarioConsignacao 'FunFormtCasaDesc("0", 0)
        subSetaVal VFX_ITENS, XLL_X, 8, XLO_ITENS!VlUnitario
        subSetaVal VFX_ITENS, XLL_X, 9, XLO_ITENS!slma_vl_CustoMedioNacional
        subSetaVal VFX_ITENS, XLL_X, 10, XLO_ITENS!slma_vl_CustoMedioIndexado
        subSetaVal VFX_ITENS, XLL_X, 11, XLO_ITENS!mate_cd_Reduzido
        subSetaVal VFX_ITENS, XLL_X, 12, XLO_ITENS!slma_vl_CustoMedioNacional
        subSetaVal VFX_ITENS, XLL_X, 13, XLO_ITENS!slma_vl_CustoMedioIndexado
        subSetaVal VFX_ITENS, XLL_X, 14, XLO_ITENS!mate_cd_Reduzido
        subSetaVal VFX_ITENS, XLL_X, 15, XLO_ITENS!slma_tx_FlagAjusteInventario
        subSetaVal VFX_ITENS, XLL_X, 16, XLO_ITENS!slma_tx_FlagAjusteInventario
     
      XLO_ITENS.MoveNext
    Loop
    TDBGrid2.ReBind
    TDBGrid2.MoveFirst
    TDBGrid1.Visible = False
    TDBGrid2.Visible = True
    Screen.MousePointer = vbDefault
    XLO_ITENS.Close 'Linha de código inserida em 13/01/09 - Patrícia
    Set XLO_ITENS = Nothing 'linha de código inserida em 16/01/09 - Patrícia
End Sub
Private Sub CmdLimpar_Click()
    Screen.MousePointer = vbHourglass
    TDBGrid1.Enabled = False
    TDBGrid1.Columns("Saldo Comprado") = FunFormtCasaDesc("0", 0)
    TDBGrid1.Columns("Saldo Doado") = FunFormtCasaDesc("0", 0)
    TDBGrid1.Columns("Saldo Consignado") = FunFormtCasaDesc("0", 0)
    TDBGrid1.Columns("Data do Inventário") = Null
    TDBGrid1.Columns("Status") = "M"
    TDBGrid1.Columns("FLAG") = "N"
    TDBGrid1.Update
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdRelatorio_Click()
    If Not FunVerifica_Permissao("FrmRelInvDivergencia", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If FunLocalizaJanelasAtivas("FrmRelInvDivergencia") <> -1 _
     Then Unload FrmRelInvDivergencia
    FrmRelInvDivergencia.Show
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
    Dim XLB_FILTRA As Boolean
    XLB_FILTRA = True
    If XFD_DTINVENTARIO <> CVDate("01/01/1800") Then
        If MsgBox("A Tabela de Inventário será reformulada, os dados preenchidos serão perdidos. Deseja continuar ?", vbYesNo + vbQuestion + _
                   vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
            XLB_FILTRA = False
        Else
            XFD_DTINVENTARIO = CVDate("01/01/1800")
        End If
    End If
    If XLB_FILTRA Then
        SubDesabilitaBotoes
        cmdSelecao.Enabled = False
        Set Formulario = TelaInventario
        subTelaValoresGlobais "P"
        MdiPrincipal.MousePointer = vbHourglass
        TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
        MdiPrincipal.MousePointer = vbDefault
        subTelaValoresGlobais "G"
        If Filtrou = True Then
            Fil = ContFil
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
            ContFil = Fil
        End If
        SubHabilitaBotoes
    End If
    TDBGrid1.SetFocus
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaInventario
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Dim XLT_SQL As String
    Dim XLL_CODALMOX As Long
    Set Formulario = TelaInventario
    
    XFD_DTINVENTARIO = "01/01/1800"
    XFB_NOVOINVENTARIO = False
    'Call subAjustaTelaLoc
    'subAjustaTelaLoc
    Me.Top = 0
    Me.Height = Resolucaoy - 1380
    Me.Width = ResolucaoX - 60
    Me.Left = 5
    TDBGrid1.Top = 20
    TDBGrid1.Left = 75
    TDBGrid1.Width = Me.Width - 300
    TDBGrid1.Height = Me.Height - TDBGrid1.Top - PanBotoes.Height - CboLocalizar.Height - CboAlmoxarifado.Height - 150
    
    TDBGrid2.Top = 20
    TDBGrid2.Left = 75
    TDBGrid2.Width = Me.Width - 300
    TDBGrid2.Height = Me.Height - TDBGrid1.Top - PanBotoes.Height - CboLocalizar.Height - CboAlmoxarifado.Height - 150

    lblLocalizar.Top = Me.TDBGrid1.Top + TDBGrid1.Height + 50
    CboLocalizar.Top = TDBGrid1.Top + TDBGrid1.Height + 50
    LblAlmoxarifado.Top = Me.TDBGrid1.Top + TDBGrid1.Height + CboLocalizar.Height + 50
    CboAlmoxarifado.Top = TDBGrid1.Top + TDBGrid1.Height + CboLocalizar.Height + 50
    PanBotoes.Top = TDBGrid1.Top + TDBGrid1.Height + CboLocalizar.Height + CboAlmoxarifado.Height + 100
    PanBotoes.Left = 75 + (TDBGrid1.Width - PanBotoes.Width) / 2
    
    'seleciona os almoxarifados da empresa
    XLT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XLT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    subManutencaoJanelasAtivas "I", "TelaInventario"
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não possui Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    CboAlmoxarifado.BoundText = XFL_ALMOXARIFADO
    
'    subContaReg Adodc1
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaInventario"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    If Not FunTabelaVazia(Adodc1) Then
        CmdAjuste.Enabled = True
        CmdLimpaInventario.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
        CboLocalizar.Enabled = True
    Else
        CmdAjuste.Enabled = False
        CmdLimpaInventario.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
        CboLocalizar.Enabled = False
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
    Dim XLB_FILTRA As Boolean
    XLB_FILTRA = True
    If XFD_DTINVENTARIO <> CVDate("01/01/1800") Then
        If MsgBox("A Tabela de Inventário será reformulada, os dados preenchidos serão perdidos. Deseja continuar ?", vbYesNo + vbQuestion + _
                   vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
            XLB_FILTRA = False
        Else
            XFD_DTINVENTARIO = CVDate("01/01/1800")
        End If
    End If
    If XLB_FILTRA Then
        SubDesabilitaBotoes
        Set Formulario = TelaInventario
        subTelaValoresGlobais "P"
        MdiPrincipal.MousePointer = vbHourglass
        TelaOrdem.Show 1
        MdiPrincipal.MousePointer = vbDefault
        subTelaValoresGlobais "G"
        SubHabilitaBotoes
        lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
        If InStr(1, xLocalCampo, ",") > 0 Then
            CboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
        Else
            CboLocalizar.ListField = xLocalCampo
        End If
        CboLocalizar.Text = ""
    End If
    TDBGrid1.SetFocus
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdAjuste.Enabled = False
    CmdLimpaInventario.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub TDBGrid1_AfterColEdit(ByVal ColIndex As Integer)
    If ColIndex = 4 Then
        If TDBGrid1.Columns("Data do Inventário") <> "" Then
            XFD_DTINVENTARIO = TDBGrid1.Columns("Data do Inventário")
        End If
    End If
End Sub

Private Sub TDBGrid1_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
'    If Not XFB_NOVOINVENTARIO Then
'        MsgBox "O formulário de inventário deve ser limpo antes de digitar os dados do novo inventário. Clique no botão 'Novo'.", vbCritical + vbOKOnly, "ATENÇÃO"
'        Cancel = True
    If TDBGrid1.Columns("FLAG") = "S" Then
        MsgBox "O inventário deste produto não pode ser alterado, pois já foi ajustado. Clique no botão 'Novo' para cadastrar um novo inventário.", vbCritical + vbOKOnly, "ATENÇÃO"
        Cancel = True
    Else
        If XFD_DTINVENTARIO = CVDate("01/01/1800") Then
            TDBGrid1.Columns("Data do Inventário") = Format(Now, "dd/mm/yyyy")
            XFD_DTINVENTARIO = Format(Now, "dd/mm/yyyy")
            If ColIndex = 4 Then
                Cancel = True
            End If
        End If
        If TDBGrid1.Columns("Data do Inventário") = "" Then
            TDBGrid1.Columns("Data do Inventário") = Format(XFD_DTINVENTARIO, "dd/mm/yyyy")
        End If
        TDBGrid1.Columns("Status") = "A"
    End If
End Sub

Private Sub TDBGrid1_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 4 Then
        If Not IsDate(TDBGrid1.Columns("Data do Inventário")) Then
            MsgBox "Data Inválida.", vbCritical
            Cancel = True
        End If
    ElseIf ColIndex = 5 Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid1.Columns("Saldo Comprado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    ElseIf ColIndex = 6 Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid1.Columns("Saldo Doado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    ElseIf ColIndex = 7 Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid1.Columns("Saldo Consignado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    End If
End Sub
Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("FLAG").CellValue(Bookmark) = "N" Then
        RowStyle.ForeColor = vbRed
    End If
End Sub
Private Sub TDBGrid1_FormatText(ByVal ColIndex As Integer, Value As Variant, Bookmark As Variant)
    If ColIndex = 0 Then
        Value = FunCodigoReduzido(Value)
    End If
End Sub
' ativa FILTRO
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     Dim XLB_FILTRA As Boolean
     CboLocalizar.BoundText = ""
     If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        XLB_FILTRA = True
        If XFD_DTINVENTARIO <> CVDate("01/01/1800") Then
            If MsgBox("A Tabela de Inventário será reformulada, os dados preenchidos serão perdidos. Deseja continuar ?", vbYesNo + vbQuestion + _
                       vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
                XLB_FILTRA = False
            Else
                XFD_DTINVENTARIO = CVDate("01/01/1800")
            End If
        End If
        If XLB_FILTRA Then
            Set Formulario = TelaInventario
            subTelaValoresGlobais "P"
            FunExecutaFiltro Adodc1, Formulario, x
            subTelaValoresGlobais "G"
        End If
     End If
     SubHabilitaBotoes
End Sub
Public Function funChecarCampos() As Boolean
    funChecarCampos = False
    'VERIFICACAO DE DATA
    If TDBGrid1.Columns("Data do Inventário").Locked = False Then
        'verifica se data foi preenchida
        If FunNulo(TDBGrid1.Columns("Data do Inventário")) = "" Then
            MsgBox "É Obrigatorio informa a data do Inventário", _
            vbCritical + vbApplicationModal, "ATENÇÃO"
            TDBGrid1.SetFocus
            TDBGrid1.Col = 4
            funChecarCampos = True
            Exit Function
        End If
        'verifica se data é data valida
        If Not IsDate(TDBGrid1.Columns("Data do Inventário")) Then
            MsgBox "A Coluda do " & TDBGrid1.Columns("Data do Inventário").Caption & _
            " tem de ser uma Data Valida", vbCritical, "ATENÇÃO"
            TDBGrid1.Columns("Data do Inventário").Value = Null
            TDBGrid1.SetFocus
            TDBGrid1.Col = 4
            funChecarCampos = True
            Exit Function
        End If
        'VERIFICA SE EXISTE COTAÇÃO PARA A DATA
        If Not FunCotacao(TDBGrid1.Columns("Data do Inventário")) Then
            funChecarCampos = True
            Exit Function
        End If
    End If
    'VERIFICA VALOR UNITARIO
    If TDBGrid1.Columns("Valor Unitário").Locked = False Then
        If TDBGrid1.Columns("Valor Unitário") = 0 Then
            MsgBox "O Valor Unitário deve ser maior que 0 (Zero)", _
            vbCritical + vbApplicationModal, "ATENÇÃO"
            TDBGrid1.SetFocus
            TDBGrid1.Col = 8
            funChecarCampos = True
            Exit Function
        End If
    End If
    'VERIFICA CAMPOS DE SALDO COMPRADO
    If TDBGrid1.Columns("Saldo Comprado").Locked = False Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Doado").Value) Then
            MsgBox "A Coluda do Saldo Comprado tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
            TDBGrid1.SetFocus
            TDBGrid1.Col = 5
            funChecarCampos = True
            Exit Function
        End If
    End If
    'VERIFICA CAMPOS DE SALDO doado
    If TDBGrid1.Columns("Saldo Doado").Locked = False Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Doado").Value) Then
            MsgBox "A Coluda do Saldo Doado tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
            TDBGrid1.SetFocus
            TDBGrid1.Col = 6
            funChecarCampos = True
            Exit Function
        End If
    End If
    'VERIFICA CAMPOS DE SALDO CONSIGNADO
    If TDBGrid1.Columns("Saldo Consignado").Locked = False Then
        If Not IsNumeric(TDBGrid1.Columns("Saldo Consignado").Value) Then
            MsgBox "A Coluda do Saldo Consignado tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
            TDBGrid1.SetFocus
            TDBGrid1.Col = 7
            funChecarCampos = True
            Exit Function
        End If
    End If
End Function
Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    If FunNuloVal(TDBGrid1.Columns("CMNacional")) = 0 Then
        TDBGrid1.Columns("Valor Unitário").Locked = False
        TDBGrid1.Columns("Valor Unitário").AllowFocus = True
    Else
        TDBGrid1.Columns("Valor Unitário").Locked = True
        TDBGrid1.Columns("Valor Unitário").AllowFocus = False
    End If
End Sub
Private Sub TDBGrid2_AfterColEdit(ByVal ColIndex As Integer)
    'Alteração em 13/01/09 - Patrícia - Atualização da data do inventário (para data atual) se o saldo do material for alterado.
        If TDBGrid2.Columns("Data do Inventário") <> "" Then
            If TDBGrid2.Columns("Data do Inventário") <> Format(XFD_DTINVENTARIO, "dd/mm/yyyy") Then
                TDBGrid2.Columns("Data do Inventário") = Format(XFD_DTINVENTARIO, "dd/mm/yyyy")
            End If
        End If
    
    If XFD_DTINVENTARIO = CVDate("01/01/1800") Then
        TDBGrid2.Columns("Data do Inventário") = Format(Now, "dd/mm/yyyy")
        XFD_DTINVENTARIO = Format(Now, "dd/mm/yyyy")
    End If
End Sub
Private Sub TDBGrid2_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
        If XFD_DTINVENTARIO = CVDate("01/01/1800") Then
            XFD_DTINVENTARIO = Format(Now, "dd/mm/yyyy")
            If ColIndex = 4 Then
                Cancel = True
            End If
        End If
        If TDBGrid2.Columns("Data do Inventário") = "" Then
            TDBGrid2.Columns("Data do Inventário") = Format(XFD_DTINVENTARIO, "dd/mm/yyyy")
        End If
        If TDBGrid2.Columns("Valor Unitário") > 0 Then 'If inserido em 07/01/09 - Patrícia. Marca como alterado apenas os materiais que possuem Valor Unitário
            TDBGrid2.Columns("Status") = "A"
        End If
End Sub
Private Sub TDBGrid2_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    If ColIndex = 4 Then
        If Not IsDate(TDBGrid2.Columns("Data do Inventário")) Then
            MsgBox "Data Inválida.", vbCritical
            Cancel = True
        End If
    ElseIf ColIndex = 5 Then
        If Not IsNumeric(TDBGrid2.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid2.Columns("Saldo Comprado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    ElseIf ColIndex = 6 Then
        If Not IsNumeric(TDBGrid2.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid2.Columns("Saldo Doado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    ElseIf ColIndex = 7 Then
        If Not IsNumeric(TDBGrid2.Columns("Saldo Doado")) Then
            MsgBox "Deve ser digitado um valor numérico!", vbCritical
            Cancel = True
        Else
            If CSng(TDBGrid2.Columns("Saldo Consignado")) < 0 Then
                MsgBox "Saldo não pode ser negativo!", vbCritical
                Cancel = True
            End If
        End If
    End If
End Sub
Private Sub TDBGrid2_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid2.Columns("FLAG").CellValue(Bookmark) = "N" Then
        RowStyle.ForeColor = vbRed
    End If
End Sub
Private Sub TDBGrid2_FormatText(ByVal ColIndex As Integer, Value As Variant, Bookmark As Variant)
    If ColIndex = 0 Then
        Value = FunCodigoReduzido(Value)
    End If
End Sub
' ativa FILTRO
Private Sub TDBGrid2_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     Dim XLB_FILTRA As Boolean
     CboLocalizar.BoundText = ""
     If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        XLB_FILTRA = True
        If XFD_DTINVENTARIO <> CVDate("01/01/1800") Then
            If MsgBox("A Tabela de Inventário será reformulada, os dados preenchidos serão perdidos. Deseja continuar ?", vbYesNo + vbQuestion + _
                       vbApplicationModal + vbDefaultButton2, "ATENÇÃo") = vbNo Then
                XLB_FILTRA = False
            Else
                XFD_DTINVENTARIO = CVDate("01/01/1800")
            End If
        End If
        If XLB_FILTRA Then
            Set Formulario = TelaInventario
            subTelaValoresGlobais "P"
            FunExecutaFiltro Adodc1, Formulario, x
            subTelaValoresGlobais "G"
        End If
     End If
     SubHabilitaBotoes
End Sub


