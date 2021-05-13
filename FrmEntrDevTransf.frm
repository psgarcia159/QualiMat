VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmEntrDevTransf 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro Devolução"
   ClientHeight    =   5370
   ClientLeft      =   2025
   ClientTop       =   2010
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   330
      Left            =   2805
      TabIndex        =   35
      Top             =   4920
      Width           =   1245
   End
   Begin VB.CommandButton CmdRetornar 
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
      Left            =   5445
      TabIndex        =   36
      Top             =   4920
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatCrOrigem 
      Height          =   330
      Left            =   240
      Top             =   5520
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
      Caption         =   "DatCrOrigem"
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
   Begin MSAdodcLib.Adodc DatMateriais 
      Height          =   330
      Left            =   3240
      Top             =   5520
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
      Caption         =   "DatMateriais"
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
   Begin MSAdodcLib.Adodc DatUnidadeFornecimento 
      Height          =   330
      Left            =   240
      Top             =   6000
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
   Begin Threed.SSFrame fraDevolucao 
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      _Version        =   65536
      _ExtentX        =   16325
      _ExtentY        =   8493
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
      Begin VB.TextBox TxtNDocumento 
         Height          =   315
         Left            =   1800
         MaxLength       =   10
         TabIndex        =   2
         Text            =   "TxtNDocume"
         Top             =   240
         Width           =   1200
      End
      Begin VB.TextBox TxtNRequisicao 
         Height          =   315
         Left            =   1800
         MaxLength       =   10
         TabIndex        =   9
         Text            =   "TxtNRequisicao"
         Top             =   960
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   5640
         TabIndex        =   11
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CalendarTitleBackColor=   -2147483637
         CalendarTrailingForeColor=   0
         Format          =   24641537
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboCrOrigem 
         Bindings        =   "FrmEntrDevTransf.frx":0000
         Height          =   315
         Left            =   3120
         TabIndex        =   6
         Top             =   600
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_Estruturado"
         Text            =   "CboCrOrigem"
      End
      Begin MSMask.MaskEdBox MskCrOrigem 
         Height          =   315
         Left            =   1800
         TabIndex        =   5
         Top             =   600
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand cmdLimpaCrOrigem 
         Height          =   315
         Left            =   8680
         TabIndex        =   7
         Top             =   600
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmEntrDevTransf.frx":001A
         Picture         =   "FrmEntrDevTransf.frx":046C
      End
      Begin Threed.SSFrame FraItens 
         Height          =   3375
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   9015
         _Version        =   65536
         _ExtentX        =   15901
         _ExtentY        =   5953
         _StockProps     =   14
         Caption         =   " Itens Devolvidos "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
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
            Left            =   7680
            TabIndex        =   16
            Top             =   240
            Width           =   1245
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
            Left            =   7680
            TabIndex        =   18
            Top             =   960
            Width           =   1245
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
            Left            =   7680
            TabIndex        =   17
            Top             =   600
            Width           =   1245
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   3045
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   7410
            _ExtentX        =   13070
            _ExtentY        =   5371
            _LayoutType     =   4
            _RowHeight      =   29
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Cod. Material"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Nome Generico"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Natureza"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Un. Forn"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Qtd."
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "###,##0.#0"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Vl Unit."
            Columns(5).DataField=   ""
            Columns(5).NumberFormat=   "###,##0.#0"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Vl Ipi"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "###,##0.#0"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "CodFabricante"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodEstoque"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "CodReduzido"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "Situacao"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "PercIpi"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "CodItem"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(13)._VlistStyle=   0
            Columns(13)._MaxComboItems=   5
            Columns(13).Caption=   "CodCategoria"
            Columns(13).DataField=   ""
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(14)._VlistStyle=   0
            Columns(14)._MaxComboItems=   5
            Columns(14).Caption=   "NatItem"
            Columns(14).DataField=   ""
            Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(15)._VlistStyle=   0
            Columns(15)._MaxComboItems=   5
            Columns(15).Caption=   "ListaAF"
            Columns(15).DataField=   ""
            Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   16
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=16"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=3572"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=3493"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049104"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
            Splits(0)._ColumnProps(19)=   "Column(2).Width=2619"
            Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2540"
            Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049104"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=24540316"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=900"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=820"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1057297"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(37)=   "Column(3)._MinWidth=24540316"
            Splits(0)._ColumnProps(38)=   "Column(4).Width=1111"
            Splits(0)._ColumnProps(39)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._WidthInPix=1032"
            Splits(0)._ColumnProps(41)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(42)=   "Column(4)._ColStyle=1057298"
            Splits(0)._ColumnProps(43)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(44)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(45)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(46)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(47)=   "Column(5).Width=1746"
            Splits(0)._ColumnProps(48)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._WidthInPix=1667"
            Splits(0)._ColumnProps(50)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(51)=   "Column(5)._ColStyle=1057298"
            Splits(0)._ColumnProps(52)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(53)=   "Column(5).FetchStyle=1"
            Splits(0)._ColumnProps(54)=   "Column(5).AllowFocus=0"
            Splits(0)._ColumnProps(55)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(56)=   "Column(6).Width=873"
            Splits(0)._ColumnProps(57)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(58)=   "Column(6)._WidthInPix=794"
            Splits(0)._ColumnProps(59)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(60)=   "Column(6).AllowSizing=0"
            Splits(0)._ColumnProps(61)=   "Column(6)._ColStyle=1049106"
            Splits(0)._ColumnProps(62)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(63)=   "Column(6).FetchStyle=1"
            Splits(0)._ColumnProps(64)=   "Column(6).AllowFocus=0"
            Splits(0)._ColumnProps(65)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(66)=   "Column(7).Width=635"
            Splits(0)._ColumnProps(67)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(68)=   "Column(7)._WidthInPix=556"
            Splits(0)._ColumnProps(69)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(70)=   "Column(7).AllowSizing=0"
            Splits(0)._ColumnProps(71)=   "Column(7)._ColStyle=1049104"
            Splits(0)._ColumnProps(72)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(73)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(74)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(75)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(76)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(77)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(78)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(79)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(80)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(81)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(82)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(83)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(84)=   "Column(8).AllowFocus=0"
            Splits(0)._ColumnProps(85)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(86)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(87)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(88)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(89)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(90)=   "Column(9).AllowSizing=0"
            Splits(0)._ColumnProps(91)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(92)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(93)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(94)=   "Column(9).AllowFocus=0"
            Splits(0)._ColumnProps(95)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(96)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(97)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(98)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(99)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(100)=   "Column(10).AllowSizing=0"
            Splits(0)._ColumnProps(101)=   "Column(10)._ColStyle=1049104"
            Splits(0)._ColumnProps(102)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(103)=   "Column(10).WrapText=1"
            Splits(0)._ColumnProps(104)=   "Column(10).AllowFocus=0"
            Splits(0)._ColumnProps(105)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(106)=   "Column(10)._MinWidth=93240864"
            Splits(0)._ColumnProps(107)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(108)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(109)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(110)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(111)=   "Column(11).AllowSizing=0"
            Splits(0)._ColumnProps(112)=   "Column(11)._ColStyle=1049104"
            Splits(0)._ColumnProps(113)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(114)=   "Column(11).WrapText=1"
            Splits(0)._ColumnProps(115)=   "Column(11).AllowFocus=0"
            Splits(0)._ColumnProps(116)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(117)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(118)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(119)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(120)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(121)=   "Column(12).AllowSizing=0"
            Splits(0)._ColumnProps(122)=   "Column(12)._ColStyle=1049104"
            Splits(0)._ColumnProps(123)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(124)=   "Column(12).WrapText=1"
            Splits(0)._ColumnProps(125)=   "Column(12).AllowFocus=0"
            Splits(0)._ColumnProps(126)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(127)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(128)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(129)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(130)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(131)=   "Column(13).AllowSizing=0"
            Splits(0)._ColumnProps(132)=   "Column(13)._ColStyle=1049104"
            Splits(0)._ColumnProps(133)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(134)=   "Column(13).WrapText=1"
            Splits(0)._ColumnProps(135)=   "Column(13).AllowFocus=0"
            Splits(0)._ColumnProps(136)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(137)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(138)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(139)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(140)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(141)=   "Column(14).AllowSizing=0"
            Splits(0)._ColumnProps(142)=   "Column(14)._ColStyle=1049104"
            Splits(0)._ColumnProps(143)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(144)=   "Column(14).WrapText=1"
            Splits(0)._ColumnProps(145)=   "Column(14).AllowFocus=0"
            Splits(0)._ColumnProps(146)=   "Column(14).Order=15"
            Splits(0)._ColumnProps(147)=   "Column(15).Width=2725"
            Splits(0)._ColumnProps(148)=   "Column(15).DividerColor=0"
            Splits(0)._ColumnProps(149)=   "Column(15)._WidthInPix=2646"
            Splits(0)._ColumnProps(150)=   "Column(15)._EditAlways=0"
            Splits(0)._ColumnProps(151)=   "Column(15).AllowSizing=0"
            Splits(0)._ColumnProps(152)=   "Column(15)._ColStyle=1049104"
            Splits(0)._ColumnProps(153)=   "Column(15).Visible=0"
            Splits(0)._ColumnProps(154)=   "Column(15).FetchStyle=1"
            Splits(0)._ColumnProps(155)=   "Column(15).AllowFocus=0"
            Splits(0)._ColumnProps(156)=   "Column(15).Order=16"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowUpdate     =   0   'False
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
            _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41,.alignment=2"
            _StyleDefs(19)  =   ":id=11,.borderColor=&H80000005&"
            _StyleDefs(20)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(21)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(22)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(23)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(24)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(25)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(26)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(27)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(28)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(29)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(30)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(31)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(32)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(33)  =   "Splits(0).Columns(0).Style:id=20,.parent=43,.alignment=2"
            _StyleDefs(34)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
            _StyleDefs(35)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
            _StyleDefs(36)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
            _StyleDefs(37)  =   "Splits(0).Columns(1).Style:id=24,.parent=43"
            _StyleDefs(38)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=44"
            _StyleDefs(39)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=45"
            _StyleDefs(40)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=47"
            _StyleDefs(41)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.wraptext=-1"
            _StyleDefs(42)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(3).Style:id=86,.parent=43,.alignment=2,.locked=-1"
            _StyleDefs(46)  =   "Splits(0).Columns(3).HeadingStyle:id=83,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(3).FooterStyle:id=84,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(3).EditorStyle:id=85,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(4).Style:id=90,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(50)  =   "Splits(0).Columns(4).HeadingStyle:id=87,.parent=44"
            _StyleDefs(51)  =   "Splits(0).Columns(4).FooterStyle:id=88,.parent=45"
            _StyleDefs(52)  =   "Splits(0).Columns(4).EditorStyle:id=89,.parent=47"
            _StyleDefs(53)  =   "Splits(0).Columns(5).Style:id=94,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(54)  =   "Splits(0).Columns(5).HeadingStyle:id=91,.parent=44"
            _StyleDefs(55)  =   "Splits(0).Columns(5).FooterStyle:id=92,.parent=45"
            _StyleDefs(56)  =   "Splits(0).Columns(5).EditorStyle:id=93,.parent=47"
            _StyleDefs(57)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1,.wraptext=0"
            _StyleDefs(58)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
            _StyleDefs(59)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
            _StyleDefs(60)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
            _StyleDefs(61)  =   "Splits(0).Columns(7).Style:id=32,.parent=43"
            _StyleDefs(62)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=44"
            _StyleDefs(63)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=45"
            _StyleDefs(64)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=47"
            _StyleDefs(65)  =   "Splits(0).Columns(8).Style:id=74,.parent=43"
            _StyleDefs(66)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=44"
            _StyleDefs(67)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=45"
            _StyleDefs(68)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=47"
            _StyleDefs(69)  =   "Splits(0).Columns(9).Style:id=78,.parent=43"
            _StyleDefs(70)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=44"
            _StyleDefs(71)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=45"
            _StyleDefs(72)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=47"
            _StyleDefs(73)  =   "Splits(0).Columns(10).Style:id=16,.parent=43"
            _StyleDefs(74)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
            _StyleDefs(75)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
            _StyleDefs(76)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
            _StyleDefs(77)  =   "Splits(0).Columns(11).Style:id=62,.parent=43"
            _StyleDefs(78)  =   "Splits(0).Columns(11).HeadingStyle:id=59,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(11).FooterStyle:id=60,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(11).EditorStyle:id=61,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(12).Style:id=66,.parent=43"
            _StyleDefs(82)  =   "Splits(0).Columns(12).HeadingStyle:id=63,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(12).FooterStyle:id=64,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(12).EditorStyle:id=65,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(13).Style:id=70,.parent=43"
            _StyleDefs(86)  =   "Splits(0).Columns(13).HeadingStyle:id=67,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(13).FooterStyle:id=68,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(13).EditorStyle:id=69,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(14).Style:id=82,.parent=43"
            _StyleDefs(90)  =   "Splits(0).Columns(14).HeadingStyle:id=79,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(14).FooterStyle:id=80,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(14).EditorStyle:id=81,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(15).Style:id=98,.parent=43,.wraptext=0"
            _StyleDefs(94)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=47"
            _StyleDefs(97)  =   "Named:id=33:Normal"
            _StyleDefs(98)  =   ":id=33,.parent=0"
            _StyleDefs(99)  =   "Named:id=34:Heading"
            _StyleDefs(100) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(101) =   ":id=34,.wraptext=-1"
            _StyleDefs(102) =   "Named:id=35:Footing"
            _StyleDefs(103) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(104) =   "Named:id=36:Selected"
            _StyleDefs(105) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(106) =   "Named:id=37:Caption"
            _StyleDefs(107) =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(108) =   "Named:id=38:HighlightRow"
            _StyleDefs(109) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(110) =   "Named:id=39:EvenRow"
            _StyleDefs(111) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(112) =   "Named:id=40:OddRow"
            _StyleDefs(113) =   ":id=40,.parent=33"
            _StyleDefs(114) =   "Named:id=41:RecordSelector"
            _StyleDefs(115) =   ":id=41,.parent=34"
            _StyleDefs(116) =   "Named:id=42:FilterBar"
            _StyleDefs(117) =   ":id=42,.parent=33"
         End
      End
      Begin VB.Label LblCodCrDestino 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblCodCrDestino"
         Enabled         =   0   'False
         Height          =   315
         Left            =   3120
         TabIndex        =   3
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         Height          =   315
         Left            =   7950
         TabIndex        =   13
         Top             =   960
         Width           =   1125
      End
      Begin VB.Label LblVlTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Left            =   6930
         TabIndex        =   12
         Top             =   1020
         Width           =   1005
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
         Left            =   3900
         TabIndex        =   10
         Top             =   1020
         Width           =   1725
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
         Left            =   180
         TabIndex        =   8
         Top             =   1020
         Width           =   1560
      End
      Begin VB.Label LblCrOrigem 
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
         Left            =   660
         TabIndex        =   4
         Top             =   660
         Width           =   1080
      End
      Begin VB.Label LblNDocumento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Nº do Documento:"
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
         Left            =   165
         TabIndex        =   1
         Top             =   300
         Width           =   1575
      End
   End
   Begin Threed.SSPanel PanCadItem 
      Height          =   1980
      Left            =   1230
      TabIndex        =   19
      Top             =   1695
      Visible         =   0   'False
      Width           =   7035
      _Version        =   65536
      _ExtentX        =   12409
      _ExtentY        =   3492
      _StockProps     =   15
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
      Enabled         =   0   'False
      Begin VB.TextBox TxtVlCustomedio 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5280
         TabIndex        =   32
         Text            =   "TxtVlCustomedio"
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox CboNatureza 
         Height          =   315
         ItemData        =   "FrmEntrDevTransf.frx":057E
         Left            =   1680
         List            =   "FrmEntrDevTransf.frx":058B
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Top             =   720
         Width           =   1575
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
         Left            =   5730
         TabIndex        =   34
         Top             =   1560
         Width           =   1140
      End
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
         Left            =   4440
         TabIndex        =   33
         Top             =   1560
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5280
         TabIndex        =   30
         Text            =   "TxtVlQuantidadeItem"
         Top             =   720
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   20
         Top             =   120
         Width           =   6795
         _Version        =   65536
         _ExtentX        =   11986
         _ExtentY        =   952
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
         Begin MSDataListLib.DataCombo CboMaterial 
            Bindings        =   "FrmEntrDevTransf.frx":05AC
            Height          =   330
            Left            =   1920
            TabIndex        =   23
            Top             =   120
            Width           =   4380
            _ExtentX        =   7726
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "mate_tx_NomeGenerico"
            BoundColumn     =   "mate_cd_Reduzido"
            Text            =   "CboMaterial"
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
         Begin MSMask.MaskEdBox mskCodMaterial 
            Height          =   315
            Left            =   960
            TabIndex        =   22
            Top             =   120
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   7
            Mask            =   "#####-#"
            PromptChar      =   " "
         End
         Begin Threed.SSCommand cmdLimpaMaterial 
            Height          =   315
            Left            =   6315
            TabIndex        =   24
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmEntrDevTransf.frx":05C7
            Picture         =   "FrmEntrDevTransf.frx":0A19
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 5 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   5
            Left            =   960
            TabIndex        =   48
            Top             =   2085
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 6:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   5
            Left            =   120
            TabIndex        =   47
            Top             =   2085
            Width           =   765
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 5 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   4
            Left            =   960
            TabIndex        =   46
            Top             =   1779
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 5:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   4
            Left            =   120
            TabIndex        =   45
            Top             =   1779
            Width           =   765
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 4 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   3
            Left            =   960
            TabIndex        =   44
            Top             =   1473
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 4:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   3
            Left            =   120
            TabIndex        =   43
            Top             =   1473
            Width           =   765
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 3 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   2
            Left            =   960
            TabIndex        =   42
            Top             =   1167
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 3:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   2
            Left            =   120
            TabIndex        =   41
            Top             =   1167
            Width           =   765
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 2 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   1
            Left            =   960
            TabIndex        =   40
            Top             =   861
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 2:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   1
            Left            =   120
            TabIndex        =   39
            Top             =   861
            Width           =   765
         End
         Begin VB.Label LblCategoria 
            BackColor       =   &H00E0E0E0&
            Caption         =   "9.99.999.9999 - Teste da descrição do Nível 1 da Categoria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   230
            Index           =   0
            Left            =   960
            TabIndex        =   37
            Top             =   585
            Width           =   5325
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nível 1:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   0
            Left            =   120
            TabIndex        =   38
            Top             =   585
            Width           =   765
         End
         Begin VB.Label LblCodMaterial 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E0E0E0&
            Caption         =   "Material:"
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
            TabIndex        =   21
            Top             =   180
            Width           =   750
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmEntrDevTransf.frx":0B2B
         Height          =   330
         Left            =   1680
         TabIndex        =   28
         Top             =   1080
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "unfo_cd_UnidadeFornecimento"
         BoundColumn     =   "fabr_cd_Codigo"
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
      Begin VB.Label LblNatureza 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Natureza Item:"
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
         Left            =   345
         TabIndex        =   25
         Top             =   780
         Width           =   1260
      End
      Begin VB.Label LblUnidade 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade:"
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
         Left            =   825
         TabIndex        =   27
         Top             =   1148
         Width           =   780
      End
      Begin VB.Label LblVlUnitario 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Vl. Unitário:"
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
         Left            =   4185
         TabIndex        =   31
         Top             =   1140
         Width           =   1020
      End
      Begin VB.Label LblQuantidade 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Quantidade:"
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
         Left            =   4155
         TabIndex        =   29
         Top             =   780
         Width           =   1050
      End
   End
End
Attribute VB_Name = "FrmEntrDevTransf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Dim XFL_CODDEVOLUCAO        As Long         'ARMAZENA A CHAVE
Dim VFX_ITENS               As New XArray   'ARMAZENA OS ITENS DA DEVOLUCAO
Dim XFT_ITENSMATERIAIS      As String       'ARMAZENA TIPO DE MOVIMENTO - I- INCLUSÃO, A- ALTERACAO
Dim XFD_ULTENTRADA          As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO

Private Sub CboCrOrigem_Change()
    If CboCrOrigem.Text <> "" Then
        DatCrOrigem.Recordset.Bookmark = CboCrOrigem.SelectedItem
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = DatCrOrigem.Recordset.Fields("cere_cd_estruturado").Value
        MskCrOrigem.Mask = pPCRmascara
    Else
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = ""
        MskCrOrigem.Mask = pPCRmascara
    End If
End Sub
Private Sub CboMaterial_Change()
    Dim XLO_CUSTOMEDIO  As Object
    Dim XLO_CATEGORIA   As Object
    If CboMaterial.Text <> "" Then
'=======================================================================================================================
'Material
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
'=======================================================================================================================
'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLO_CATEGORIA.Fields("cate_cd_UltNivel")
        XLO_CATEGORIA.Close
'=======================================================================================================================
'Natureza do material
        CboNatureza.ListIndex = 0
'=======================================================================================================================
'unidades de Fornecimento
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDados DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
'=======================================================================================================================
'CUSTOM MEDIO
        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & XFT_CODALMOXARIFADO & _
                  "' AND mate_cd_reduzido=" & DatMateriais.Recordset.Fields("mate_cd_reduzido")
        SubQOpenRecordset XLO_CUSTOMEDIO, XGT_SQL, Estatico
        If Not XLO_CUSTOMEDIO.EOF Then
            If FunNuloVal(XLO_CUSTOMEDIO.Fields("slma_vl_CustoMedioNacional")) = 0 Then
                TxtVlCustomedio.Text = 0
                TxtVlCustomedio.Enabled = True
            Else
                TxtVlCustomedio.Text = XLO_CUSTOMEDIO.Fields("slma_vl_CustoMedioNacional")
                TxtVlCustomedio.Enabled = False
                LblVlUnitario.Enabled = False
            End If
        Else
            TxtVlCustomedio.Text = 0
            TxtVlCustomedio.Enabled = True
            LblVlUnitario.Enabled = True
        End If
        XLO_CUSTOMEDIO.Close
'=======================================================================================================================
'ativa campos
        LblNatureza.Enabled = True
        CboNatureza.Enabled = True
        LblUnidade.Enabled = True
        CboUnidadeFornecimento.Enabled = True
        LblQuantidade.Enabled = True
        TxtVlQuantidade.Enabled = True
        LblVlUnitario.Enabled = TxtVlCustomedio.Enabled
        CmdConfirmarItem.Enabled = True
    Else
        SubAjustaPainelCategoria "", pCategoriaNivel
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        LblNatureza.Enabled = False
        CboNatureza.Enabled = False
        CboNatureza.ListIndex = -1
        LblUnidade.Enabled = False
        CboUnidadeFornecimento.BoundText = ""
        CboUnidadeFornecimento.Enabled = False
        LblQuantidade.Enabled = False
        TxtVlQuantidade.Text = 0
        TxtVlQuantidade.Enabled = False
        LblVlUnitario.Enabled = False
        TxtVlCustomedio.Text = 0
        CmdConfirmarItem.Enabled = False
    End If
End Sub

Private Sub CboUnidadeFornecimento_Change()
    Dim XLF_QTATUAL As Double
    Dim XLF_QTNOVA  As Double
    Dim XLF_FATOR   As Double
    'CONVERTE UNIDADE
    If FunNulo(CboUnidadeFornecimento.Text) <> "" Then
        If CboUnidadeFornecimento.Text <> XFT_UNIITEM Then
            XLF_QTATUAL = TxtVlQuantidade.Text
            If XLF_QTATUAL <> 0 Then
                XLF_QTNOVA = FunConverteUnContr(CboMaterial.BoundText, _
                            FunNuloVal(TxtVlQuantidade.Text), _
                            XFT_UNIITEM, CboUnidadeFornecimento.Text)
                TxtVlQuantidade.Text = CDbl(XLF_QTNOVA)
                TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
                XLF_FATOR = XLF_QTATUAL / XLF_QTNOVA
            Else
                If FunNulo(XFT_UNIITEM) = "" Then
                    XFT_UNIITEM = CboUnidadeFornecimento.Text
                End If
                XLF_QTNOVA = FunConverteUnContr(CboMaterial.BoundText, _
                            "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                XLF_FATOR = XLF_QTNOVA / 1
            End If
            TxtVlCustomedio.Text = TxtVlCustomedio.Text * XLF_FATOR
            TxtVlCustomedio.Text = FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub

Private Sub CmdAlterar_Click()
    If VFX_ITENS(0, 0) <> Empty Then
        XFT_ITENSMATERIAIS = "A"
        TDBGrid1.Enabled = False
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        TxtVlCustomedio.Text = 0
        TxtVlQuantidade.Text = 0
        CboMaterial.Text = ""
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
        CboMaterial.Enabled = False
        mskCodMaterial.Enabled = False
        LblCodMaterial.Enabled = False
        XFT_UNIITEM = TDBGrid1.Columns("Un. Forn").Value
        CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
        For XGI_INDICE = 0 To LblCategoria.UBound - 1
            LblCategoria(XGI_INDICE).Enabled = False
        Next
        Select Case TDBGrid1.Columns("NatItem").Value
            Case "N"
                CboNatureza.ListIndex = 0
            Case "D"
                CboNatureza.ListIndex = 2
            Case "C"
                CboNatureza.ListIndex = 1
        End Select
        CboNatureza.Enabled = False
        TxtVlCustomedio.Text = FunFormtCasaDesc(FunNuloVal(TDBGrid1.Columns("Vl Unit.").Value), 0)
        TxtVlQuantidade.Text = FunFormtCasaDesc(FunNuloVal(TDBGrid1.Columns("Qtd.").Value), 0)
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdRetornar.Enabled = False
        TxtVlQuantidade.SetFocus
    End If
End Sub
Private Sub CmdConfirmarItem_Click()
    Dim XLT_NATUREZA As String, XLT_SIGLANAT As String
    'verifica informações dos Itens
    mskCodMaterial.PromptInclude = False
    If Len(Trim((mskCodMaterial.Text))) = 0 Then
        MsgBox "O Material é Obrigatório", vbCritical, "ATENÇÃO"
        mskCodMaterial.PromptInclude = True
        mskCodMaterial.SetFocus
        Exit Sub
    End If
    mskCodMaterial.PromptInclude = True
    'quantidade
    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
        MsgBox "A Quantidade é Obrigatória", vbCritical, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlQuantidade.Text) Then
        MsgBox "Quantidade deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlQuantidade.Text) = 0 Then
        MsgBox "A Quantidade tem de Ser maior que 0 (Zero)", vbCritical, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    'valor unitario
    If Len(Trim(TxtVlCustomedio.Text)) = 0 Then
        MsgBox "O Valor Unitário é Obrigatória", vbCritical, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlCustomedio.Text) Then
        MsgBox "O Valor Unitário deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlCustomedio.Text) = 0 Then
        MsgBox "O Valor Unitário tem de Ser maior que 0 (Zero)", vbCritical, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    'verifica se item ja cadastrado
    If XFT_ITENSMATERIAIS = "I" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 9) = FunNulo(DatMateriais.Recordset!mate_cd_Reduzido) And _
               VFX_ITENS(XGI_INDICE, 2) = FunNulo(CboNatureza.Text) And _
               VFX_ITENS(XGI_INDICE, 8) <> "E" Then
                MsgBox "Item Já Cadastrado", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        Next
    End If
    If CboNatureza.ListIndex = -1 Then
        MsgBox "A Natureza do Item é Obrigatória", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    'SELECIONA A NATUREZA
    Select Case CboNatureza.ListIndex
        Case 0
            XLT_NATUREZA = "Comprado"
            XLT_SIGLANAT = "N"
        Case 1
            XLT_NATUREZA = "Consignado"
            XLT_SIGLANAT = "C"
        Case 2
            XLT_NATUREZA = "Doado"
            XLT_SIGLANAT = "D"
    End Select
    'grava
    If XFT_ITENSMATERIAIS = "I" Then
        subInsereRegistroVetor Array( _
            Format(DatMateriais.Recordset!mate_cd_Reduzido, "00000") & "-" & DatMateriais.Recordset!mate_nr_Digito, _
            FunNulo(DatMateriais.Recordset!mate_tx_NomeGenerico), _
            XLT_NATUREZA, CboUnidadeFornecimento.BoundText, FunFormtCasaDesc(TxtVlQuantidade.Text, 0), _
            FunFormtCasaDesc(TxtVlCustomedio.Text, 0), 0, 0, FunNulo(DatMateriais.Recordset!mate_cd_Estoque), _
            FunNulo(DatMateriais.Recordset!mate_cd_Reduzido), XFT_ITENSMATERIAIS, _
            0, "", FunNulo(DatMateriais.Recordset.Fields("cate_cd_Categoria")), _
            XLT_SIGLANAT, ""), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        VFX_ITENS(TDBGrid1.row, 3) = CboUnidadeFornecimento.BoundText
        VFX_ITENS(TDBGrid1.row, 4) = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        VFX_ITENS(TDBGrid1.row, 5) = FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
        VFX_ITENS(TDBGrid1.row, 10) = XFT_ITENSMATERIAIS
        TDBGrid1.ReBind
    End If
    PanCadItem.Enabled = False
    PanCadItem.Visible = False
    fraDevolucao.Enabled = True
    CmdGravar.Enabled = True
    CmdRetornar.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    TDBGrid1.SetFocus
    subAtualizaVlTotal
End Sub
Private Sub CmdExcluir_Click()
    On Error GoTo ErroExcluir
    If VFX_ITENS(0, 0) <> Empty Then
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Exclusão ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "EXCLUSÃO") = vbYes Then
                TDBGrid1.Columns("Situacao").Text = "E"
                TDBGrid1.Update
            End If
        Else
            For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                If TDBGrid1.row <> XGI_INDICE Then
                    If VFX_ITENS(XGI_INDICE, 6) = TDBGrid1.Columns("CodReduzido") And _
                       VFX_ITENS(XGI_INDICE, 2) = TDBGrid1.Columns("Natureza") And _
                       VFX_ITENS(XGI_INDICE, 8) <> "E" Then
                        MsgBox "Já Existe um Item Cadadastra com Este material, Ele não pode ser Recuperado", vbInformation + vbOKOnly, "ATENÇÃO"
                        Exit Sub
                    End If
                End If
            Next
            If MsgBox("Item Excluido, Confirma Recuperação do Item ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "EXCLUSÃO") = vbYes Then
                TDBGrid1.Columns("Situacao").Text = " "
                TDBGrid1.Update
            End If
        End If
        subAtualizaVlTotal
    End If
    Exit Sub
ErroExcluir:
    funTrataErros (ComMensagem)
    Resume Next
End Sub
Private Sub CmdInserir_Click()
    XFT_ITENSMATERIAIS = "I"
    SubAjustaPainelCategoria "", pCategoriaNivel
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    CboMaterial.BoundText = ""
    CboMaterial.Enabled = True
    XFT_UNIITEM = ""
    mskCodMaterial.Enabled = True
    LblCodMaterial.Enabled = True
    For XGI_INDICE = 0 To LblCategoria.UBound - 1
        LblCategoria(XGI_INDICE).Enabled = True
    Next
    LblNatureza.Enabled = False
    CboNatureza.ListIndex = 0
    CboNatureza.Enabled = False
    LblUnidade.Enabled = False
    CboUnidadeFornecimento.BoundText = ""
    CboUnidadeFornecimento.Enabled = False
    LblQuantidade.Enabled = False
    TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
    TxtVlQuantidade.Enabled = False
    LblVlUnitario.Enabled = False
    TxtVlCustomedio.Text = FunFormtCasaDesc("0", 0)
    TxtVlCustomedio.Enabled = False
    fraDevolucao.Enabled = False
    CmdConfirmarItem.Enabled = False
    CmdGravar.Enabled = False
    CmdRetornar.Enabled = False
    mskCodMaterial.SetFocus
End Sub
Private Sub CmdLimpaCrOrigem_Click()
    CboCrOrigem.BoundText = ""
End Sub
Private Sub cmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub
' Cancela operacao
Private Sub CmdRetornar_Click()
    Unload Me
End Sub
Private Sub CmdSairItem_Click()
    PanCadItem.Visible = False
    PanCadItem.Enabled = False
    fraDevolucao.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    CmdGravar.Enabled = True
    CmdRetornar.Enabled = True
End Sub
'Carregando Formulario
Private Sub Form_Load()
    'objeto
    Dim XLO_ULTENTRADA As Object
'=======================================================================================================================
    Set Formulario = FrmEntrDevTransf
'=======================================================================================================================
'seleciona dados do almoxarifado
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    SubQOpenRecordset XLO_ULTENTRADA, XGT_SQL, Estatico
    LblCodCrDestino.Caption = XLO_ULTENTRADA.Fields("cere_cd_Estruturado").Value
    LblCodCrDestino.Enabled = False
    XLO_ULTENTRADA.Close
'=======================================================================================================================
'seleciona os outros CR
    Select Case XGT_ESTOQUEENTRADA
        Case 4  'DEVOLUCAO
            XGT_SQL = "SELECT * FROM CentroResultados WHERE " & _
                      "empr_cd_empresa=" & PCodEmpresa & _
                      " AND cere_cd_Pcr<>'" & XFT_CODALMOXARIFADO & "' ORDER BY cere_tx_Descricao"
        Case 5  'TRANFERENCIA
        XGT_SQL = "SELECT * FROM CentroResultados WHERE " & _
                  "empr_cd_empresa=" & PCodEmpresa & _
                  "  AND cere_cd_Pcr<>'" & XFT_CODALMOXARIFADO & _
                  "' AND cere_bl_ContrAlmoxarifado='S' ORDER BY cere_tx_Descricao"
    End Select
    subConectarControleDados DatCrOrigem, XGT_SQL, Estatico
'=======================================================================================================================
    Select Case XGT_ESTOQUEENTRADA
        Case "0"    'INVENTARIO
            FrmEntrDevTransf.Caption = "Cadastro de Ajuste de Inventário"
            LblDtDevolucao.Caption = "Data do Inventário:"
            FraItens.Caption = " Itens Inventariados "
        Case "4"    'DEVOLUÇÃO
            FrmEntrDevTransf.Caption = "Cadastro de Devolução"
            LblDtDevolucao.Caption = "Data de Devolução:"
            FraItens.Caption = " Itens Devolvidos "
        Case "5"    'TRANSFERENCIA
            FrmEntrDevTransf.Caption = "Cadastro de Transferência"
            LblDtDevolucao.Caption = "Data de Transferência:"
            FraItens.Caption = " Itens Transferidos "
    End Select
'=======================================================================================================================
    'MATERIAIS - combo
    XGT_SQL = "SELECT * FROM ConsESTMateriaisComboInv "
    If XGT_ESTOQUEENTRADA = "0" Then
        XGT_SQL = XGT_SQL & " WHERE slma_bl_inventario='S' AND cere_cd_Pcr='" & _
        XFT_CODALMOXARIFADO & "'"
    Else
        XGT_SQL = XGT_SQL & " WHERE cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    End If
    XGT_SQL = XGT_SQL & " ORDER BY mate_tx_NomeGenerico"
    subConectarControleDados DatMateriais, XGT_SQL, Estatico
'=======================================================================================================================
    'PREPARA PAINEL INFORMATIVO DO MATERIAL
    'Valores padrão
    PanCadItem.Height = 1980
    PanCadItem.Top = 1695
    PanCategoria.Height = 540
    LblNatureza.Top = 780
    CboNatureza.Top = 720
    LblUnidade.Top = 1148
    CboUnidadeFornecimento.Top = 1080
    LblQuantidade.Top = 780
    TxtVlQuantidade.Top = 720
    LblVlUnitario.Top = 1148
    TxtVlCustomedio.Top = 1080
    CmdConfirmarItem.Top = 1560
    CmdSairItem.Top = 1560
    PanCadItem.Height = PanCadItem.Height + (pCategoriaNivel * 300)
    PanCadItem.Top = PanCadItem.Top - (pCategoriaNivel * 150)
    PanCategoria.Height = PanCategoria.Height + (pCategoriaNivel * 300)
    LblNatureza.Top = LblNatureza.Top + (pCategoriaNivel * 300)
    CboNatureza.Top = CboNatureza.Top + (pCategoriaNivel * 300)
    LblUnidade.Top = LblUnidade.Top + (pCategoriaNivel * 300)
    CboUnidadeFornecimento.Top = CboUnidadeFornecimento.Top + (pCategoriaNivel * 300)
    LblVlUnitario.Top = LblVlUnitario.Top + (pCategoriaNivel * 300)
    TxtVlCustomedio.Top = TxtVlCustomedio.Top + (pCategoriaNivel * 300)
    LblQuantidade.Top = LblQuantidade.Top + (pCategoriaNivel * 300)
    TxtVlQuantidade.Top = TxtVlQuantidade.Top + (pCategoriaNivel * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
    CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)
    
    'PEGA ULTIMA ENTRADA
    XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
              XFT_CODALMOXARIFADO & "' AND enma_cd_NaturezaDocumento='" & _
              XGT_ESTOQUEENTRADA & "' ORDER BY enma_dt_Entrada DESC"
    SubQOpenRecordset XLO_ULTENTRADA, XGT_SQL, Estatico
    If Not XLO_ULTENTRADA.EOF Then
        XFD_ULTENTRADA = XLO_ULTENTRADA.Fields("enma_dt_Entrada")
    Else
        XFD_ULTENTRADA = Date
    End If
    XLO_ULTENTRADA.Close
    
    If XInserir = "I" Then
        FrmEntrDevTransf.Caption = FrmEntrDevTransf.Caption & " - Inclusão"
        XFL_CODDEVOLUCAO = Chave
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        FrmEntrDevTransf.Caption = FrmEntrDevTransf.Caption & " - Alteração"
        XFL_CODDEVOLUCAO = Chave
        subPreencheCampos
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    TxtNDocumento.Text = ""
    If XGT_ESTOQUEENTRADA <> "0" Then
        CboCrOrigem.BoundText = ""
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = ""
        MskCrOrigem.Mask = pPCRmascara
    Else
        CboCrOrigem.BoundText = XFT_CODALMOXARIFADO
        CboCrOrigem.Enabled = False
        MskCrOrigem.Enabled = False
        CmdInserir.Enabled = False
        CmdLimpaCrOrigem.Enabled = False
    End If
    TxtNRequisicao.Text = ""
    DtpDTMovimento.Value = Date
    LblValorTotal.Caption = FormatNumber(0, 4)
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    Screen.MousePointer = vbDefault
End Sub
'preenche campos
Sub subPreencheCampos()
    
    'VARIAVEIS
    Dim XLT_CODMATERIAL As String
    
    'OBJETOS
    Dim XLO_ENTRADA As Object
    Dim XLO_ITENS   As Object
    
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
    If Not XLO_ENTRADA.EOF Then
        TxtNDocumento.Text = FunNulo(XLO_ENTRADA.Fields("enma_nr_NotaFiscal"))
        DatCrOrigem.Recordset.MoveFirst
        DatCrOrigem.Recordset.Find "cere_cd_pcr = '" & XLO_ENTRADA.Fields("cere_cd_PcrSaida") & "'"
        CboCrOrigem.BoundText = DatCrOrigem.Recordset.Fields("cere_cd_estruturado").Value
        CboCrOrigem.Enabled = False
        MskCrOrigem.Enabled = False
        CmdLimpaCrOrigem.Enabled = False
        TxtNRequisicao.Text = FunNulo(XLO_ENTRADA.Fields("enma_nr_Requisicao"))
        DtpDTMovimento.Value = FunNulo(XLO_ENTRADA.Fields("enma_dt_Entrada"))
        LblValorTotal.Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA.Fields("enma_vl_ValorMercadoria")), 2)
        
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & Chave
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        If XLO_ITENS.RecordCount > 0 Then
            XLO_ITENS.MoveFirst
            Do While Not XLO_ITENS.EOF
                If VFX_ITENS(0, 0) = Empty Then
                    XGI_INDICE = 0
                Else
                    VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                    XGI_INDICE = VFX_ITENS.UpperBound(1)
                End If
                XLT_CODMATERIAL = Format(XLO_ITENS.Fields("mate_cd_reduzido").Value, "00000") & "-" _
                                       & XLO_ITENS.Fields("mate_nr_Digito").Value
                VFX_ITENS(XGI_INDICE, 0) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS.Fields("mate_tx_NomeGenerico").Value)
                Select Case FunNulo(XLO_ITENS.Fields("iten_cd_NaturezaItem").Value)
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 2) = "Comprado"
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 2) = "Doado"
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 2) = "Consignado"
                End Select
                VFX_ITENS(XGI_INDICE, 3) = FunNulo(XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value)
                VFX_ITENS(XGI_INDICE, 4) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("iten_vl_QuantItem").Value), 0)
                VFX_ITENS(XGI_INDICE, 5) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("iten_vl_UnitarioItem").Value), 0)
                VFX_ITENS(XGI_INDICE, 6) = 0
                VFX_ITENS(XGI_INDICE, 7) = 0
                VFX_ITENS(XGI_INDICE, 8) = FunNulo(XLO_ITENS.Fields("mate_cd_Estoque").Value)
                VFX_ITENS(XGI_INDICE, 9) = FunNulo(XLO_ITENS.Fields("mate_cd_reduzido").Value)
                VFX_ITENS(XGI_INDICE, 10) = ""
                VFX_ITENS(XGI_INDICE, 11) = 0
                VFX_ITENS(XGI_INDICE, 12) = FunNuloVal(XLO_ITENS.Fields("iten_cd_Codigo").Value)
                VFX_ITENS(XGI_INDICE, 13) = FunNuloVal(XLO_ITENS.Fields("cate_cd_categoria").Value)
                VFX_ITENS(XGI_INDICE, 14) = FunNuloVal(XLO_ITENS.Fields("iten_cd_NaturezaItem").Value)
                VFX_ITENS(XGI_INDICE, 15) = ""
                XLO_ITENS.MoveNext
                
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
    End If
    If XGT_ESTOQUEENTRADA = "0" Then
        TxtNDocumento.Enabled = False
        CmdInserir.Enabled = False
        CmdExcluir.Enabled = False
        DtpDTMovimento.Enabled = False
    End If
    Screen.MousePointer = vbDefault
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
'    On Error GoTo TrataErro
'=====================================================================================================
'VARIAVEIS
    Dim XLL_CODITEM As Long

'=====================================================================================================
'OBJETOS
    Dim XLO_DEVOLUCAO As ADODB.Recordset
    Dim XLO_ITEM      As ADODB.Recordset

    If funChecarCampos Then Exit Sub
    Screen.MousePointer = vbHourglass

    Conexao.BeginTrans

    If XInserir = "I" Then
'=====================================================================================================
'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem= -1"
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
        XLO_DEVOLUCAO.AddNew
'=====================================================================================================
'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & XFL_CODDEVOLUCAO
        SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
    End If
'=====================================================================================================
'DADOS DA NOTA
    XLO_DEVOLUCAO.Fields("enma_dt_Entrada") = DtpDTMovimento.Value
    XLO_DEVOLUCAO.Fields("cere_cd_PcrEntrada") = XFT_CODALMOXARIFADO
    XLO_DEVOLUCAO.Fields("cere_cd_PcrSaida") = DatCrOrigem.Recordset.Fields("cere_cd_Pcr")
'=====================================================================================================
'VALORES
    XLO_DEVOLUCAO.Fields("enma_vl_ValorMercadoria") = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_DEVOLUCAO.Fields("enma_vl_Frete") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_Seguro") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_OutrasDespesas") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_Desconto") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_Ipi") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_BaseIcms") = 0
    XLO_DEVOLUCAO.Fields("enma_vl_Icms") = 0
    XLO_DEVOLUCAO.Fields("enma_cd_NaturezaDocumento") = XGT_ESTOQUEENTRADA
    XLO_DEVOLUCAO.Fields("func_cd_operador") = func_cd_operador
    XLO_DEVOLUCAO.Fields("enma_tx_PossuiAF") = "N"
    XLO_DEVOLUCAO.Fields("enma_tx_FreteFob") = "N"
    XLO_DEVOLUCAO.Fields("enma_tx_AplicacaoDireta") = "N"
    XLO_DEVOLUCAO.Update

'=====================================================================================================
'Colocar esta condição se precisar setar o registro criado
'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    XFL_CODDEVOLUCAO = XLO_DEVOLUCAO.Fields("enma_nr_Ordem")
    Chave = XLO_DEVOLUCAO.Fields("enma_nr_Ordem")
    XLO_DEVOLUCAO.Close

    If FunNulo(TxtNDocumento.Text) = "" Then
        TxtNDocumento.Text = Format(XFL_CODDEVOLUCAO, "0000") & "/" & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE EntradaMateriais SET enma_nr_NotaFiscal = '" & _
              TxtNDocumento.Text & "'"
    If FunNulo(TxtNRequisicao.Text) = "" Then
        XGT_SQL = XGT_SQL & _
                  ", enma_nr_Requisicao = 'RM-" & Format(XFL_CODDEVOLUCAO, "0000'")
    Else
        XGT_SQL = XGT_SQL & _
                  ", enma_nr_Requisicao = '" & FunNulo(TxtNRequisicao.Text) & "'"
    End If
    XGT_SQL = XGT_SQL & " WHERE enma_nr_Ordem = " & XFL_CODDEVOLUCAO
    Conexao.Execute XGT_SQL
    Conexao.CommitTrans

'=====================================================================================================
'GRAVA ITENS
'SELECIONA LISTA DE ITENS
    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
              XFL_CODDEVOLUCAO
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    Conexao.BeginTrans
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 9) & _
                  " AND iten_cd_NaturezaItem='" & VFX_ITENS(XGI_INDICE, 14) & "'"
        XLO_ITEM.Filter = XGT_SQL
        If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
            If XLO_ITEM.RecordCount = 0 Then
                XLO_ITEM.AddNew
                XLO_ITEM.Fields("enma_nr_Ordem") = XFL_CODDEVOLUCAO
                XLO_ITEM.Fields("mate_cd_Reduzido") = VFX_ITENS(XGI_INDICE, 9)
                XLO_ITEM.Fields("iten_cd_NaturezaItem") = VFX_ITENS(XGI_INDICE, 14)
            Else
                XLL_CODITEM = XLO_ITEM.Fields("iten_cd_Codigo")
            End If
            XLO_ITEM.Fields("fabr_cd_Codigo") = Null
            XLO_ITEM.Fields("unfo_cd_UnidadeFornecimento") = VFX_ITENS(XGI_INDICE, 3)
            XLO_ITEM.Fields("iten_vl_UnitarioItem") = CDbl(VFX_ITENS(XGI_INDICE, 5))
            XLO_ITEM.Fields("iten_vl_QuantItem") = CDbl(VFX_ITENS(XGI_INDICE, 4))
            XLO_ITEM.Fields("iten_vl_PercIPI") = 0
            XLO_ITEM.Fields("iten_tx_ListaAF") = ""
            XLO_ITEM.Fields("iten_dt_Movimento") = DtpDTMovimento.Value
            XLO_ITEM.Update
        Else
            If XLO_ITEM.RecordCount <> 0 Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
    Next
    Conexao.CommitTrans
    XLO_ITEM.Close
    
'=====================================================================================================
'atualiza inventário
    If XGT_ESTOQUEENTRADA = "0" Then
        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                  XFT_CODALMOXARIFADO & "'"
        SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            XLO_ITEM.Filter = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 9)
            Conexao.BeginTrans
            If VFX_ITENS(XGI_INDICE, 14) = "N" Then
                If XLO_ITEM.Fields("slma_vl_InventarioNormal") <> _
                FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4)) Then
                    XLO_ITEM.Fields("slma_vl_InventarioNormal") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                                                                  VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4))
                End If
            End If
            If VFX_ITENS(XGI_INDICE, 14) = "D" Then
                If XLO_ITEM.Fields("slma_vl_InventarioDoacao") <> _
                FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4)) Then
                    XLO_ITEM.Fields("slma_vl_InventarioDoacao") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                                                                  VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4))
                End If
            ElseIf VFX_ITENS(XGI_INDICE, 14) = "C" Then
                If XLO_ITEM.Fields("slma_vl_InventarioConsignacao") <> _
                FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4)) Then
                    XLO_ITEM.Fields("slma_vl_InventarioConsignacao") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                                                                    VFX_ITENS(XGI_INDICE, 3), VFX_ITENS(XGI_INDICE, 4))
                End If
            End If
            XLO_ITEM.Update
            Conexao.CommitTrans
        Next
        XLO_ITEM.Close
    End If
    
'=====================================================================================================
'atualiza saldo do material e Custo Medio
    If XInserir = "I" Then
        If DtpDTMovimento.Value = XFD_ULTENTRADA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
            SubInclusaoSalCMEntrada XGT_ESTOQUEENTRADA, LblValorTotal.Caption, False, _
                             0, 0, 0, _
                             0, 0, 0, _
                             VFX_ITENS, XFT_CODALMOXARIFADO, DtpDTMovimento.Value
        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
            SubSaldoCMTotal VFX_ITENS
        End If
    Else
        SubSaldoCMTotal VFX_ITENS
    End If
    Screen.MousePointer = vbDefault
    Unload Formulario

    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Screen.MousePointer = vbDefault
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmEntrDevTransf
    If TxtNDocumento.Enabled Then
        TxtNDocumento.SetFocus
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
    Dim XLO_NDOC As Object
    funChecarCampos = True
    If FunObrigatorioCBO(CboCrOrigem, "O Centro de Custo Origem é Obrigatório") Then Exit Function
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 8) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If
    If DtpDTMovimento.Value > Date Then
        MsgBox "A Data de Devolução Não pode ser Superior a data Corrente", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    If XInserir = "I" Then
        If FunNulo(TxtNDocumento.Text) <> "" Then
            XGT_SQL = "SELECT COUNT(*) AS NDOCEXISTE FROM EntradaMateriais WHERE cere_cd_PcrEntrada='" & _
                      XFT_CODALMOXARIFADO & "' AND enma_nr_NotaFiscal='" & TxtNDocumento.Text & "' AND enma_cd_NaturezaDocumento='" & XGT_ESTOQUEENTRADA & "'"
            SubQOpenRecordset XLO_NDOC, XGT_SQL, Estatico
            If XLO_NDOC.Fields("NDOCEXISTE") > 0 Then
                MsgBox "Ja Existe uma " & IIf(XGT_ESTOQUEENTRADA = "4", "Devolução", _
                "Transferência") & " com este Número", vbCritical + vbOKOnly, "ATENÇÃO"
                XLO_NDOC.Close
                Exit Function
            End If
            XLO_NDOC.Close
        End If
    End If
    funChecarCampos = False
End Function

Private Sub mskCodMaterial_GotFocus()
    subSelecionaMSK mskCodMaterial
End Sub
Private Sub mskCodMaterial_LostFocus()
    mskCodMaterial.PromptInclude = False
    If Len(Trim(mskCodMaterial.Text)) <> 0 Then
        mskCodMaterial.Text = Format(mskCodMaterial.Text, "00000\-0")
        mskCodMaterial.PromptInclude = True
        If Right(mskCodMaterial.Text, 1) = FunDigMaterial(Left(mskCodMaterial.Text, 5)) Then
            CboMaterial.BoundText = CLng(Left(mskCodMaterial.Text, 5))
            If CboMaterial.Text = "" Then
                MsgBox "Não existe Material com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            End If
        Else
            MsgBox "Digito do Material esta Incorreto", vbInformation + vbOKOnly, "ATENÇÃO"
        End If
    End If
    mskCodMaterial.PromptInclude = True
End Sub
Private Sub MskCrOrigem_GotFocus()
    subSelecionaMSK MskCrOrigem
End Sub
Private Sub MskCrOrigem_LostFocus()
    MskCrOrigem.PromptInclude = False
    If Len(Trim(MskCrOrigem.Text)) <> 0 Then
        MskCrOrigem.Text = Format(MskCrOrigem.Text, Replace(pPCRmascara, "9", "0"))
        MskCrOrigem.PromptInclude = True
        If MskCrOrigem.Text = LblCodCrDestino.Caption Then
            MsgBox "O almoxarifado Central não Pode ser Utilizado neste Caso", _
            vbCritical + vbOKOnly, "ATENÇÃO"
            MskCrOrigem.SetFocus
        Else
            CboCrOrigem.BoundText = MskCrOrigem.Text
            If CboCrOrigem.Text = "" Then
                MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
                MskCrOrigem.SetFocus
            End If
        End If
    End If
    MskCrOrigem.PromptInclude = True
End Sub
Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub
Private Sub TxtVlCustomedio_GotFocus()
    subSelecionaTXT TxtVlCustomedio
End Sub
Private Sub TxtVlQuantidade_GotFocus()
    subSelecionaTXT TxtVlQuantidade
End Sub
Private Sub TxtVlQuantidade_LostFocus()
    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
        TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
    Else
        If IsNumeric(TxtVlQuantidade.Text) Then
            TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        Else
            TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
        End If
    End If
End Sub
Public Sub subAtualizaVlTotal()
    LblValorTotal.Caption = 0
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 8) <> "E" Then
            LblValorTotal.Caption = CDbl(LblValorTotal.Caption) + _
                                (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5))
            LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 2)
        End If
    Next
End Sub
