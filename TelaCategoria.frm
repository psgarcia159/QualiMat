VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaCategorias 
   Caption         =   "Tabela de Categorias"
   ClientHeight    =   4560
   ClientLeft      =   2400
   ClientTop       =   2190
   ClientWidth     =   8880
   Icon            =   "TelaCategoria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanImportacao 
      Height          =   810
      Left            =   1335
      TabIndex        =   31
      Top             =   1695
      Visible         =   0   'False
      Width           =   6285
      _Version        =   65536
      _ExtentX        =   11086
      _ExtentY        =   1429
      _StockProps     =   15
      Caption         =   "Importando..."
      BackColor       =   13160660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   2
      BevelInner      =   1
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   240
      Top             =   5040
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   661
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   4125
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
      Begin VB.CommandButton CmdImportar 
         Caption         =   "I&mportar"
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
         Left            =   1129
         TabIndex        =   30
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdQD 
         BackColor       =   &H000000C0&
         Caption         =   "&QD"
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
         Left            =   3015
         MaskColor       =   &H00FF0000&
         TabIndex        =   28
         Top             =   30
         Visible         =   0   'False
         Width           =   660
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
         Left            =   15
         TabIndex        =   2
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
         Left            =   2243
         TabIndex        =   3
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
         Left            =   3357
         TabIndex        =   4
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdRemoverFiltro 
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
         Left            =   4471
         TabIndex        =   5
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
         Left            =   5585
         TabIndex        =   6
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
         Left            =   6699
         TabIndex        =   7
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
         Left            =   7815
         TabIndex        =   8
         Top             =   15
         Width           =   1020
      End
   End
   Begin MSDataListLib.DataCombo CboLocalizar 
      Bindings        =   "TelaCategoria.frx":08CA
      Height          =   315
      Left            =   2835
      TabIndex        =   1
      Top             =   3720
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cate_cd_Estruturado"
      BoundColumn     =   "cate_cd_Categoria"
      Text            =   "CboLocalizar"
   End
   Begin MSAdodcLib.Adodc DatPlcoEstoque 
      Height          =   375
      Left            =   240
      Top             =   5520
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   661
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
      Caption         =   "DatPlcoEstoque"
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
   Begin MSAdodcLib.Adodc DatPlcoAplicacao 
      Height          =   375
      Left            =   240
      Top             =   6000
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   661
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
      Caption         =   "DatPlcoAplicacao"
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
   Begin Threed.SSPanel PanCategoria 
      Height          =   2355
      Left            =   353
      TabIndex        =   11
      Top             =   1103
      Visible         =   0   'False
      Width           =   8175
      _Version        =   65536
      _ExtentX        =   14420
      _ExtentY        =   4154
      _StockProps     =   15
      Caption         =   " Cadastro de Categoria"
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
      Begin VB.TextBox TxtUnOrcada 
         Height          =   315
         Left            =   1680
         MaxLength       =   2
         TabIndex        =   20
         Top             =   1800
         Width           =   465
      End
      Begin MSMask.MaskEdBox MskCategoria 
         Height          =   315
         Left            =   1680
         TabIndex        =   12
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   12
         Mask            =   "999.99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskPlcoEstoque 
         Height          =   315
         Left            =   1680
         TabIndex        =   14
         Top             =   1080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPlcoEstoque 
         Bindings        =   "TelaCategoria.frx":08DF
         Height          =   330
         Left            =   3240
         TabIndex        =   15
         Top             =   1080
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "CboPlcoEstoque"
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
      Begin VB.CommandButton CmdCancelar 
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
         Height          =   375
         Left            =   6795
         TabIndex        =   22
         Top             =   1845
         Width           =   975
      End
      Begin VB.CommandButton CmdConfirmar 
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
         Height          =   375
         Left            =   5760
         TabIndex        =   21
         Top             =   1845
         Width           =   975
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   13
         Top             =   720
         Width           =   5835
      End
      Begin MSDataListLib.DataCombo CboPlcoAplicacao 
         Bindings        =   "TelaCategoria.frx":08FC
         Height          =   330
         Left            =   3240
         TabIndex        =   18
         Top             =   1440
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   "CboPlcoAplicacao"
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
      Begin MSMask.MaskEdBox MskPlcoAplicacao 
         Height          =   315
         Left            =   1680
         TabIndex        =   17
         Top             =   1440
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimparPlcoEstoque 
         Height          =   315
         Left            =   7680
         TabIndex        =   16
         Top             =   1080
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaCategoria.frx":091B
         Picture         =   "TelaCategoria.frx":0D6D
      End
      Begin Threed.SSCommand CmdLimparPlcoAplicacao 
         Height          =   315
         Left            =   7680
         TabIndex        =   19
         Top             =   1440
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaCategoria.frx":0E7F
         Picture         =   "TelaCategoria.frx":12D1
      End
      Begin VB.Label LblUnOrcada 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade Orçada:"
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
         Left            =   135
         TabIndex        =   29
         Top             =   1875
         Width           =   1530
      End
      Begin VB.Label LblExemplo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   3480
         TabIndex        =   27
         Top             =   390
         Width           =   2010
      End
      Begin VB.Label LblCategoria 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Categoria:"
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
         Left            =   120
         TabIndex        =   26
         Top             =   400
         Width           =   1530
      End
      Begin VB.Label lblPlcoaplicacao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Conta Aplicação:"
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
         Left            =   120
         TabIndex        =   25
         Top             =   1485
         Width           =   1530
      End
      Begin VB.Label LblPlcoEstoque 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Conta Estoque:"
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
         Left            =   120
         TabIndex        =   24
         Top             =   1125
         Width           =   1530
      End
      Begin VB.Label LblDescricao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   765
         Width           =   1530
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaCategoria.frx":13E3
      Height          =   3585
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   6324
      _LayoutType     =   4
      _RowHeight      =   20
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Categoria"
      Columns(0).DataField=   "cate_cd_Estruturado"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Descrição"
      Columns(1).DataField=   "cate_tx_descricao"
      Columns(1).NumberFormat=   "Currency"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Conta Estoque"
      Columns(2).DataField=   "DESCESTRESTOQUE"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Conta Aplicação"
      Columns(3).DataField=   "DESCESTRAPLICACAO"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "CodCategoria"
      Columns(4).DataField=   "cate_cd_Categoria"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   5
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=5"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2302"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2223"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=532"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=49"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=5292"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=5212"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=532"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(1)._MinWidth=55313876"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=3704"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=3625"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=532"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(24)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=532"
      Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(31)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(35)=   "Column(4).AllowSizing=0"
      Splits(0)._ColumnProps(36)=   "Column(4)._ColStyle=532"
      Splits(0)._ColumnProps(37)=   "Column(4).Visible=0"
      Splits(0)._ColumnProps(38)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(40)=   "Column(4)._MinWidth=-1"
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
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=3"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=54,.parent=13,.alignment=3"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=51,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=52,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=53,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=32,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=46,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=50,.parent=13,.wraptext=0"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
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
      _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=39:EvenRow"
      _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(67)  =   "Named:id=40:OddRow"
      _StyleDefs(68)  =   ":id=40,.parent=33"
      _StyleDefs(69)  =   "Named:id=41:RecordSelector"
      _StyleDefs(70)  =   ":id=41,.parent=34"
      _StyleDefs(71)  =   "Named:id=42:FilterBar"
      _StyleDefs(72)  =   ":id=42,.parent=33"
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   8355
      Top             =   3645
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Categoria:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1350
      TabIndex        =   9
      Top             =   3780
      Width           =   1395
   End
End
Attribute VB_Name = "TelaCategorias"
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
' Desabilita os Botões da Tela
Private Sub subDesabilitaBotoes()
    CboLocalizar.Enabled = False
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    Cmdimprimir.Enabled = False
    TDBGrid1.Enabled = False
    CmdOrdem.Enabled = False
    CmdSair.Enabled = False
End Sub
'Combo de localização
Private Sub cboLocalizar_Change()

  If CboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
  End If

End Sub

'quando o plano de contas é alterado
Private Sub CboPlcoAplicacao_Change()
    If CboPlcoAplicacao.Text <> "" Then
        DatPlcoAplicacao.Recordset.Bookmark = CboPlcoAplicacao.SelectedItem
        MskPlcoAplicacao.PromptInclude = False
        MskPlcoAplicacao.Text = CboPlcoAplicacao.BoundText
        MskPlcoAplicacao.PromptInclude = True
        If DatPlcoAplicacao.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlcoAplicacao.SetFocus
        End If
    End If
End Sub
'quando o plano de contas é alterado
Private Sub CboPlcoEstoque_Change()
    If CboPlcoEstoque.Text <> "" Then
        DatPlcoEstoque.Recordset.Bookmark = CboPlcoEstoque.SelectedItem
        MskPlcoAplicacao.PromptInclude = False
        MskPlcoEstoque.Text = CboPlcoEstoque.BoundText
        If DatPlcoEstoque.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlcoEstoque.SetFocus
        End If
        MskPlcoAplicacao.PromptInclude = True
    End If
End Sub
'Cancela gravação
Private Sub CmdCancelar_Click()
    If Not Adodc1.Recordset.EOF Then
        Adodc1.Recordset.CancelUpdate
    End If
    PanBotoes.Enabled = True
    PanCategoria.Visible = False
    PanCategoria.Enabled = True
    subHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
'confirma gravação
Private Sub CmdConfirmar_Click()
    Dim XLI_ULTNIVEL    As Integer  'ULTIMO NIVEL DA CATEGORIA
    Dim XLI_TAMNIVEL    As Integer  'TAMANHO DO ULTIMO NIVEL
    Dim XLO_CATEGORIA   As Object   'QUERY DA TABELA CATEGORIAPLANOCONTAS
    Dim XLL_CATEGORIA   As Long     'CODIGO DA CATEGORIA
    Dim XLO_EMPRESA     As Object
    On Error GoTo MostraErro
    Dim handle As Long
    
    'checa  entradas
    If funChecarCampos Then Exit Sub
    Screen.MousePointer = vbHourglass
        
    Conexao.BeginTrans
    
    'manutençao da categoria
    'INCLUSÃO
    If PanCategoria.Tag = "I" Then
        XLI_ULTNIVEL = FunDefineUltimoNivel(MskCategoria.Text)
        XLI_TAMNIVEL = FunTamanhoNivel(MskCategoria.Text, XLI_ULTNIVEL)
        XGT_SQL = "INSERT INTO categorias(cate_tx_Descricao, " & _
                  "cate_cd_Estruturado, cate_cd_UltNivel, " & _
                  "cate_nr_TamNivel, cate_tx_UnOrcado) VALUES ('" & _
                  FunNulo(TxtDescricao.Text) & "', '" & _
                  FunNulo(MskCategoria.Text) & "', " & _
                  XLI_ULTNIVEL & ", " & _
                  XLI_TAMNIVEL & ", " & _
                  funNuloString(TxtUnOrcada.Text) & ")"
    'ALTERAÇÃO
    Else
        XGT_SQL = "UPDATE categorias " & _
                  "SET cate_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "', " & _
                      "cate_tx_UnOrcado = '" & FunNulo(TxtUnOrcada.Text) & "' " & _
                  "WHERE cate_cd_categoria = " & PanCategoria.Tag
    End If
    Conexao.Execute XGT_SQL
    

    'PEGA A CODIGO DA CATEGORIA
    If PanCategoria.Tag = "I" Then
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Estruturado='" & FunNulo(MskCategoria.Text) & "'"
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        XLL_CATEGORIA = XLO_CATEGORIA.Fields("cate_cd_categoria")
        XLO_CATEGORIA.Close
    Else
        XLL_CATEGORIA = PanCategoria.Tag
    End If
    Chave = XLL_CATEGORIA
    
    If PanCategoria.Tag = "I" Then
        XGT_SQL = "SELECT * FROM Empresas"
        SubQOpenRecordset XLO_EMPRESA, XGT_SQL, Estatico
        
        XGT_SQL = "SELECT * FROM CategoriaPlanoContas WHERE cate_cd_categoria=" & XLL_CATEGORIA
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        Do While Not XLO_EMPRESA.EOF
            XLO_CATEGORIA.Filter = "empr_cd_empresa = " & XLO_EMPRESA!empr_cd_empresa
            If XLO_CATEGORIA.EOF Then
                XGT_SQL = "INSERT CategoriaPlanoContas (empr_cd_empresa, cate_cd_categoria)" & _
                          "VALUES (" & XLO_EMPRESA!empr_cd_empresa & ", " & _
                          XLL_CATEGORIA & ") "
    
                Conexao.Execute XGT_SQL
    
                XLO_CATEGORIA.Close
                XLO_CATEGORIA.Open
                XLO_CATEGORIA.MoveFirst
            End If
            XLO_EMPRESA.MoveNext
        Loop
        FRM_QUANTID = funOperacaoQuantid("+")
    End If
    
    
    

    'MANUTENÇÃO DAS CONTAS
'    If FunDefineUltimoNivel(MskCategoria.Text) = XGI_PCATEGORIANVFINANCEIRO Then
        XGT_SQL = "UPDATE CategoriaPlanoContas SET " & _
                 "  ctpl_cd_ContaEstoque=" & IIf(FunNulo(CboPlcoEstoque.BoundText) = "", "NULL", _
                 DatPlcoEstoque.Recordset.Fields("plco_cd_Conta")) & _
                 ", ctpl_cd_ContaAplicacao=" & IIf(FunNulo(CboPlcoAplicacao.BoundText) = "", "NULL", _
                 DatPlcoAplicacao.Recordset.Fields("plco_cd_Conta")) & _
                 " WHERE cate_cd_categoria=" & XLL_CATEGORIA & " AND empr_cd_Empresa=" & PCodEmpresa
        
        Conexao.Execute XGT_SQL
        
'    End If
    
    
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL


'    Adodc1.Refresh
    CboLocalizar.BoundText = Chave
    If Not IsNull(CboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = CboLocalizar.SelectedItem
    PanCategoria.Visible = False
    PanCategoria.Enabled = False
    PanBotoes.Enabled = True
    subHabilitaBotoes

    TDBGrid1.Enabled = True
    Screen.MousePointer = vbDefault
    
    Conexao.CommitTrans
    
    Exit Sub

  Conexao.RollbackTrans
  
MostraErro:




   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each errLoop In Conexao.Errors
      StrError = "Error #" & errLoop.Number & vbCr & _
         "   " & errLoop.Description & vbCr & _
         "   (Source: " & errLoop.Source & ")" & vbCr & _
         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
         "   (NativeError: " & errLoop.NativeError & ")" & vbCr

       MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"

   Next
   
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
    Dim XLT_NIVELSUP As String      'NIVEL SUPERIOR
    Dim XLO_EXISTE As Object        'OBJETO DE PESQUISA
    
    funChecarCampos = True
    'Verifica se uma conta anterior já foi cadastrada
    XLT_NIVELSUP = FunVerificaContaAnt(MskCategoria.Text)
    If XLT_NIVELSUP <> "" Then
        SubQOpenRecordset XLO_EXISTE, "SELECT * FROM categorias WHERE cate_cd_estruturado = '" & XLT_NIVELSUP & "'", Estatico
        If XLO_EXISTE.EOF Then
           MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskCategoria.SetFocus
           XLO_EXISTE.Close
           Exit Function
        End If
        XLO_EXISTE.Close
    End If
    
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioMSK(MskCategoria, "Código Estruturado da Categoria é Obrigatória") Then Exit Function
    If FunObrigatorioTXT(TxtDescricao, "A Descrição é Obrigatória") Then Exit Function
    'verifica se conta pode ser cadastrada
'    If Len(Trim(MskPlcoEstoque.Text)) <> 0 Or Len(Trim(MskPlcoAplicacao.Text)) <> 0 Then
'        If FunDefineUltimoNivel(MskCategoria.Text) <> XGI_PCATEGORIANVFINANCEIRO Then
'            MsgBox "Não é permitido incluir Conta Estoque ou Aplicação a Este Nível de Categoria", vbCritical, "ATENÇÃO"
'            Exit Function
'        End If
'    End If
    'Verifica se só está atribuindo contas de nível analítico
    If CboPlcoAplicacao.BoundText <> "" Then
      If DatPlcoAplicacao.Recordset.Fields("plco_tx_tipo") <> "A" And CboPlcoAplicacao.Text <> "" Then
          MsgBox "A Conta Aplicação não é um item analítico do Plano de Contas, logo não pode ser atribuído a uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
          CboPlcoAplicacao.SetFocus
          Exit Function
      End If
    End If
    
    If CboPlcoEstoque.BoundText <> "" Then
      If DatPlcoEstoque.Recordset.Fields("plco_tx_tipo") <> "A" And CboPlcoEstoque.Text <> "" Then
          MsgBox "A Conta Estoque não é um item analítico do Plano de Contas, logo não pode ser atribuído a uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
          CboPlcoEstoque.SetFocus
          Exit Function
      End If
    End If
    
    'verifica se ja existe categoria
    If PanCategoria.Tag = "I" Then
        SubQOpenRecordset XLO_EXISTE, "SELECT * FROM categorias WHERE cate_cd_estruturado = '" & _
        MskCategoria.Text & "'", Dinamico
        If Not XLO_EXISTE.EOF Then
           MsgBox "O Código Estrutural já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskCategoria.SetFocus
           XLO_EXISTE.Close
           Exit Function
        End If
        XLO_EXISTE.Close
    End If

    funChecarCampos = False
End Function

Private Sub CmdImportar_Click()
    Dim XLO_PARCELA As Object   'Recordset para abrir as parcelas
    Dim XLT_CATEGORIA As String 'Armazena o código estruturado da categoria
    Dim XLT_DESCRICAO As String 'Armazena a descrição da categoria
    Dim XLT_MODELO As String    'Armazena o môdelo do material descrito
    Dim XLT_UNIDADE As String   'Unidade
    Dim XLT_TEXTO As String     'Text do string
    Dim XLT_SQL As String       'Prepara Select
    Dim XLO_EXISTE As Object    'Objeto para verificação dos dados
    Dim XLT_EXISTEMAT As String 'Identifica se deve gravar o material
    Dim XLI_ULTNIVEL As Integer 'Identifica o último nível do código estruturado
    Dim XLI_TAMNIVEL As Integer 'Identifica o tamanho do código estruturado
    Dim XLT_ULTCODEST As String 'Último código de estoque
    Dim XLL_CODCATEGORIA As Long
    Dim XLL_CODIGOMATERIAL      As Long   'Armazena a chave
    Dim XLL_NUMREG  As Long
    Dim XLL_NUMREGI  As Long
    Dim XLL_NUMREGA  As Long
       
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    End If
    
    If DlgAbrirFigura.FileName <> "" Then
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If
    
    PanImportacao.Top = (TDBGrid1.Height - PanImportacao.Height) / 3
    PanImportacao.Left = (TDBGrid1.Width - PanImportacao.Width) / 2
    PanImportacao.Visible = True
    XLL_NUMREG = 0
    XLL_NUMREGI = 0
    XLL_NUMREGA = 0

    Open XGT_LOCALARQ For Input Access Read As #1
    While Not EOF(1)
       Line Input #1, XLT_TEXTO

       'Categoria da Costa Andrade
       XLT_CATEGORIA = Mid(XLT_TEXTO, 1, 1) + "." + Mid(XLT_TEXTO, 2, 2) + "." + Mid(XLT_TEXTO, 5, 3)
'If XLT_CATEGORIA = "3.03.001" Then
'Print XLT_CATEGORIA
'End If
       XLT_DESCRICAO = Trim(Mid(XLT_TEXTO, 8, 40))
       XLT_UNIDADE = Trim(Mid(XLT_TEXTO, 48, 5))
       XLT_MODELO = Trim(Mid(XLT_TEXTO, 53, 10))
       XLT_EXISTEMAT = "S"
       XLI_ULTNIVEL = 3
       XLI_TAMNIVEL = 8
       XLT_ULTCODEST = "0001"
       If Mid(XLT_CATEGORIA, 3, 2) = "00" Then
            XLT_EXISTEMAT = "N"
            XLI_ULTNIVEL = 1
            XLI_TAMNIVEL = 2
            XLT_ULTCODEST = "0000"
            XLT_CATEGORIA = Left(XLT_CATEGORIA, 2) + "  .   "
       End If
       If Mid(XLT_CATEGORIA, 6, 3) = "000" Then
            XLT_EXISTEMAT = "N"
            XLI_ULTNIVEL = 2
            XLI_TAMNIVEL = 5
            XLT_ULTCODEST = "0000"
            XLT_CATEGORIA = Left(XLT_CATEGORIA, 5) + "   "
       End If
      
        XLL_NUMREG = XLL_NUMREG + 1
        
        Conexao.BeginTrans
       'Checar existência da Obra no QualiMAT - se não existir emitir mensagem e sair da rotina
        XGT_SQL = "SELECT * FROM Categorias " & _
                   "WHERE cate_cd_estruturado = '" & XLT_CATEGORIA & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If XLO_EXISTE.EOF Then
            'MsgBox "Esta Obra não foi associada a um Centro de Custo. Associe e retorne à importação.", vbCritical + vbOKOnly, "ATENÇÃO"
            XLO_EXISTE.Close
            XLL_NUMREGI = XLL_NUMREGI + 1
            'Grava Categoria
            XGT_SQL = "SELECT * FROM Categorias "
            SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
            XLO_EXISTE.AddNew
            XLO_EXISTE!cate_tx_descricao = XLT_DESCRICAO
            XLO_EXISTE!cate_cd_estruturado = XLT_CATEGORIA
            XLO_EXISTE!cate_cd_UltNivel = XLI_ULTNIVEL
            XLO_EXISTE!cate_cd_UltCodEstoque = XLT_ULTCODEST
            XLO_EXISTE!cate_nr_TamNivel = XLI_TAMNIVEL
            XLO_EXISTE!cate_tx_UnOrcado = Left(XLT_UNIDADE, 2)
            
            XLO_EXISTE.Update
            XLL_CODCATEGORIA = XLO_EXISTE!cate_cd_categoria
            XLO_EXISTE.Close
            
            'Grava Plano de contas por categoria por empresa
            XGT_SQL = "SELECT * FROM Empresas"
            SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
            Do While Not XLO_EXISTE.EOF
                XGT_SQL = "INSERT CategoriaPlanoContas (empr_cd_empresa, cate_cd_categoria)" & _
                          "VALUES (" & XLO_EXISTE!empr_cd_empresa & ", " & _
                          XLL_CODCATEGORIA & ") "
                Conexao.Execute XGT_SQL
                XLO_EXISTE.MoveNext
            Loop
            XLO_EXISTE.Close
            
            'Gravar Material
            If XLT_EXISTEMAT = "S" Then
                XGT_SQL = "SELECT * FROM Materiais "
                SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
                XLO_EXISTE.AddNew
                XLO_EXISTE!mate_cd_Estoque = XLT_ULTCODEST
                'XLO_EXISTE!mate_nr_digito = XLL_CODCATEGORIA
                XLO_EXISTE!cate_cd_categoria = XLL_CODCATEGORIA
                XLO_EXISTE!mate_tx_NomeBase = XLT_DESCRICAO
                XLO_EXISTE!mate_tx_NomeGenerico = XLT_DESCRICAO
                XLO_EXISTE!mate_tx_descricao = XLT_DESCRICAO
                XLO_EXISTE!mate_nr_percipi = 0
                
                XLO_EXISTE.Update
                XLL_CODIGOMATERIAL = XLO_EXISTE!mate_cd_Reduzido
                XLO_EXISTE.Close
                XGT_SQL = "UPDATE Materiais SET mate_nr_Digito =" & _
                          FunDigMaterial(Format(XLL_CODIGOMATERIAL, "00000")) & _
                          " WHERE mate_cd_Reduzido = " & Str(XLL_CODIGOMATERIAL)
                Conexao.Execute XGT_SQL
                'Insere dados na tabela de saldos do material
                XLT_SQL = "INSERT INTO SaldoMateriais ( " & _
                               "cere_cd_Pcr, mate_cd_Reduzido, " & _
                               "slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                               "slma_vl_SaldoConsignacao, " & _
                               "slma_vl_InventarioNormal, slma_vl_InventarioDoacao, " & _
                               "slma_vl_InventarioConsignacao, slma_vl_CustoMedioNacional, " & _
                               "slma_vl_CustoMedioIndexado, slma_bl_inventario, " & _
                               "slma_vl_EstoqueMinimo, slma_vl_EstoqueMaximo, " & _
                               "slma_vl_PontoReposicao, slma_Tx_Local) " & _
                          "SELECT " & _
                               "CentroResultados.cere_cd_Pcr, " & Str(XLL_CODIGOMATERIAL) & ", " & _
                               "0, 0, " & _
                               "0, 0, " & _
                               "0, " & _
                               "0, 0, " & _
                               "0, 'S', " & _
                               "0, 0, " & _
                               "0, Null " & _
                            "From CentroResultados WHERE CentroResultados.cere_bl_ContrAlmoxarifado='S'"
                Conexao.Execute XLT_SQL
                'Grava dados da unidades deste material
                XGT_SQL = "SELECT * FROM UnidadesFornecimento "
                SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
                'inclusao
                XLO_EXISTE.AddNew
                XLO_EXISTE!mate_cd_Reduzido.Value = XLL_CODIGOMATERIAL
                XLO_EXISTE!unfo_cd_UnidadeFornecimento.Value = Left(XLT_UNIDADE, 2)
                XLO_EXISTE!unfo_vl_unidadepadrao.Value = 1
                XLO_EXISTE!unfo_bl_UnidadePadrao = "S"
                XLO_EXISTE!unfo_vl_unidadeFornecimento = 1
                XLO_EXISTE!unfo_bl_UnidadeFornecimento = "S"
                XLO_EXISTE.Update
                XLO_EXISTE.Close
            End If
        Else
            XLO_EXISTE.Close
        End If
      
        Conexao.CommitTrans
        PanImportacao.Caption = "IMPORTANDO MATERIAL " & XLT_CATEGORIA & " -  TOTAL: " & CStr(XLL_NUMREG) & "  -  INSERIDOS: " & CStr(XLL_NUMREGI)
            
    Wend
    MsgBox ("Importacao realizada c/ sucesso !")
    PanImportacao.Visible = False
Close #1
    
subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL

End Sub

Private Sub CmdLimparPlcoAplicacao_Click()
    CboPlcoAplicacao.BoundText = ""
    MskPlcoAplicacao.PromptInclude = False
    MskPlcoAplicacao.Text = ""
    MskPlcoAplicacao.PromptInclude = True
End Sub
Private Sub CmdLimparPlcoEstoque_Click()
    CboPlcoEstoque.BoundText = 0
    MskPlcoEstoque.PromptInclude = False
    MskPlcoEstoque.Text = ""
    MskPlcoEstoque.PromptInclude = True
End Sub

Private Sub CmdQD_Click()
    Dim XLO_EXISTE As Object
    Dim XLL_CODCATEGORIA As Long
    Dim XLL_CODMATERIAL As Long
    Dim XLT_CODESTMATERIAL As String
    
    Conexao.BeginTrans
    'Criar CategoriasPlanoContas para todas as empresas criadas
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM Categorias", Estatico
    Do While Not XLO_EXISTE.EOF
        XLL_CODCATEGORIA = XLO_EXISTE!cate_cd_categoria
        XGT_SQL = "INSERT INTO CategoriaPlanoContas ( " & _
                       "cate_cd_categoria, " & _
                       "empr_cd_empresa) " & _
                  "SELECT " & _
                       CStr(XLL_CODCATEGORIA) & ", " & _
                       "Empresas.empr_cd_empresa " & _
                    "FROM Empresas"
        Conexao.Execute XGT_SQL
        XLO_EXISTE.MoveNext
    Loop
    XLO_EXISTE.Close
    
    'Verificações em toda a tabela de materiais
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM materiais ORDER BY cate_cd_categoria, mate_cd_estoque", Estatico
    Do While Not XLO_EXISTE.EOF
        XLL_CODMATERIAL = XLO_EXISTE!mate_cd_Reduzido
        XLT_CODESTMATERIAL = Format(XLO_EXISTE!mate_cd_Estoque, "0000")
        'Atualizar o dígito verificador do código reduzido do material
        XGT_SQL = "UPDATE Materiais SET mate_nr_Digito =" & _
                  FunDigMaterial(Format(XLL_CODMATERIAL, "00000")) & _
                  " WHERE mate_cd_Reduzido = " & CStr(XLL_CODMATERIAL)
        Conexao.Execute XGT_SQL
        'Atualizar último código de estoque na tabela de CATEGORIAS
        XGT_SQL = "UPDATE Categorias SET cate_cd_UltCodEstoque =" & XLT_CODESTMATERIAL & _
                  " WHERE cate_cd_categoria = " & CStr(XLO_EXISTE!cate_cd_categoria)
        Conexao.Execute XGT_SQL
        'Atualizar Saldo dos Materias para os centro de resultados que controlam estoque
'        XGT_SQL = "INSERT INTO SaldoMateriais ( " & _
'                       "cere_cd_Pcr, mate_cd_Reduzido, " & _
'                       "slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
'                       "slma_vl_SaldoConsignacao, " & _
'                       "slma_vl_InventarioNormal, slma_vl_InventarioDoacao, " & _
'                       "slma_vl_InventarioConsignacao, slma_vl_CustoMedioNacional, " & _
'                       "slma_vl_CustoMedioIndexado, slma_bl_inventario, " & _
'                       "slma_vl_EstoqueMinimo, slma_vl_EstoqueMaximo, " & _
'                       "slma_vl_PontoReposicao, slma_Tx_Local) " & _
'                  "SELECT " & _
'                       "CentroResultados.cere_cd_Pcr, " & Chave & ", " & _
'                       "0, 0, " & _
'                       "0, 0, " & _
'                       "0, " & _
'                       "0, 0, " & _
'                       "0, '" & XLT_INVENTARIO & "', " & _
'                       Str(CDbl(TxtEstMinimo.Text)) & ", " & Str(CDbl(TxtEstMaximo.Text)) & ", " & _
'                       Str(CDbl(TxtReposicao.Text)) & ", '" & FunNulo(TxtLocalizacao.Text) & "' " & _
'                    "From CentroResultados WHERE CentroResultados.cere_bl_ContrAlmoxarifado='S'"
'        Conexao.Execute XGT_SQL
        
        XLO_EXISTE.MoveNext
    Loop
    XLO_EXISTE.Close
    'Formatar último número de estoque (bug ?)
    'Fiz a formatação abaixo pelo Query Analizer, pois no VB não estava fazendo...???
'    XGT_SQL = "UPDATE Categorias SET cate_cd_UltCodEstoque = right('0000' + cate_cd_UltCodEstoque, 4)"
    Conexao.CommitTrans

End Sub

'remove filtro
Private Sub CmdRemoverFiltro_Click()
    Dim Fil As Integer
    
    subDesabilitaBotoes
    CmdRemoverFiltro.Enabled = False
    Set Formulario = TelaCategorias
    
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
    
    subHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
'impressão da listagem
Private Sub cmdImprimir_Click()
    subDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Categorias")
    subHabilitaBotoes
End Sub
'altera registro
Private Sub CmdAlterar_Click()
    TelaCategorias.MousePointer = vbHourglass
    PanCategoria.Tag = Adodc1.Recordset("cate_cd_categoria")
    PanBotoes.Enabled = False
    PanCategoria.Visible = True
    PanCategoria.Enabled = True
    PanCategoria.Left = (TDBGrid1.Width - PanCategoria.Width) / 2
    PanCategoria.Top = (TDBGrid1.Height - PanCategoria.Height) / 2
    PanCategoria.Caption = " Alteração da Categoria"
    LblExemplo.Caption = "(Ex.: " & pCategoriaMascara & ")"
    MskCategoria.Mask = pCategoriaMascara
    MskCategoria.PromptInclude = False
    MskCategoria.Text = Adodc1.Recordset.Fields("cate_cd_estruturado")
    MskCategoria.PromptInclude = True
    MskCategoria.Enabled = True
    TxtDescricao.Text = FunNulo(Adodc1.Recordset.Fields("cate_tx_descricao").Value)
    TxtUnOrcada.Text = FunNulo(Adodc1.Recordset.Fields("cate_tx_unorcado").Value)
    MskPlcoEstoque.PromptInclude = False
    MskPlcoEstoque.Text = ""
    MskPlcoEstoque.PromptInclude = True
    MskPlcoAplicacao.PromptInclude = False
    MskPlcoAplicacao.Text = ""
    MskPlcoAplicacao.PromptInclude = True
    CboPlcoEstoque.BoundText = FunNulo(Adodc1.Recordset.Fields("ContEstCodReduzido").Value)
    CboPlcoEstoque_Change
    CboPlcoAplicacao.BoundText = FunNulo(Adodc1.Recordset.Fields("ContAplCodReduzido").Value)
    CboPlcoAplicacao_Change
    subDesabilitaBotoes
    TxtDescricao.SetFocus
    TelaCategorias.MousePointer = vbDefault
End Sub
'inclusão de novo registro
Private Sub CmdInserir_Click()
    TelaCategorias.MousePointer = vbHourglass
    PanCategoria.Tag = "I"
    PanBotoes.Enabled = False
    PanCategoria.Visible = True
    PanCategoria.Enabled = True
    PanCategoria.Left = (TDBGrid1.Width - PanCategoria.Width) / 2
    PanCategoria.Top = (TDBGrid1.Height - PanCategoria.Height) / 2
    PanCategoria.Caption = " Inserção da Categoria"
    LblExemplo.Caption = "(Ex.: " & pCategoriaMascara & ")"
    MskCategoria.Mask = pCategoriaMascara
    MskCategoria.Enabled = True
    MskCategoria.PromptInclude = False
    MskCategoria.Text = ""
    MskCategoria.PromptInclude = True
    TxtDescricao.Text = ""
    TxtUnOrcada.Text = ""
    CboPlcoEstoque.Text = ""
    CboPlcoAplicacao.Text = ""
    MskPlcoEstoque.PromptInclude = False
    MskPlcoEstoque.Text = ""
    MskPlcoEstoque.PromptInclude = True
    MskPlcoAplicacao.PromptInclude = False
    MskPlcoAplicacao.Text = ""
    MskPlcoAplicacao.PromptInclude = True
    
    subDesabilitaBotoes
    MskCategoria.SetFocus
    TelaCategorias.MousePointer = vbDefault
End Sub
'ordena grid
Private Sub CmdOrdem_Click()
    subDesabilitaBotoes
    Set Formulario = TelaCategorias
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaOrdem.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        CboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        CboLocalizar.ListField = xLocalCampo
    End If
    CboLocalizar.Text = ""
End Sub
'excluir registro
Private Sub CmdExcluir_Click()
    Dim Houve_Erro As Integer
    Dim XLO_EXISTE As Object
    
    Dim XLO_VERIFICACAO As New ADODB.Recordset
    Dim XLT_CAR As String
    Dim XLL_CONTADOR As Long
    Dim XLT_CONTA As String
    Dim XLT_SQL As String
    Dim Posicao As Variant

    Houve_Erro = False
    Posicao = Adodc1.Recordset.Bookmark
    
    'Verifica se tem alguma categoria inferior cadastrada
    XLT_CAR = ""
    XLT_CONTA = Adodc1.Recordset.Fields("cate_cd_estruturado")
    XLL_CONTADOR = 1
    Do While XLL_CONTADOR <= Len(XLT_CONTA)
      If Mid(XLT_CONTA, XLL_CONTADOR, 1) = " " Then
          Exit Do
      Else
          XLT_CAR = XLT_CAR & Mid(XLT_CONTA, XLL_CONTADOR, 1)
      End If
      XLL_CONTADOR = XLL_CONTADOR + 1
    Loop
    
    XLT_SQL = "SELECT cate_cd_estruturado FROM Categorias WHERE cate_cd_estruturado LIKE '" & XLT_CAR & "%' AND cate_cd_estruturado <> '" & XLT_CONTA & "'"
    SubQOpenRecordset XLO_VERIFICACAO, XLT_SQL, Estatico
    If Not XLO_VERIFICACAO.EOF Then
      MsgBox "Existe cadastro de uma categoria de nível inferior que necessita ser excluída antes desta exclusão.", vbCritical + vbOKOnly, "ATENÇÃO"
      XLO_VERIFICACAO.Close
      Me.MousePointer = vbDefault
      subHabilitaBotoes
      Exit Sub
    End If
    XLO_VERIFICACAO.Close
    Set XLO_VERIFICACAO = Nothing

    'Verifica se a CATEGORIA relacionamento ESTA RELACIONADA
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM materiais WHERE cate_cd_categoria =" & Adodc1.Recordset.Fields("cate_cd_categoria"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "A Categoria possui Material Relacionado. Não é possível excluí-la.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close

    subDesabilitaBotoes

     'Confirma exclusão
    If MsgBox("Confirma Remoção do Registro ?", vbCritical + vbYesNo + vbApplicationModal, "CUIDADO") = vbYes Then
       On Error GoTo RotuloErro
       Conexao.BeginTrans
       XGT_SQL = "DELETE FROM CategoriaPlanoContas WHERE cate_cd_categoria = " & Adodc1.Recordset.Fields("cate_cd_categoria")
       Conexao.Execute XGT_SQL
       XGT_SQL = "DELETE FROM categorias WHERE cate_cd_categoria = " & Adodc1.Recordset.Fields("cate_cd_categoria")
       Conexao.Execute XGT_SQL
       Conexao.CommitTrans
        If Houve_Erro = False Then
            FRM_QUANTID = funOperacaoQuantid("-")
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        End If
    End If

    subHabilitaBotoes

    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    'Posicionando o cursor na linha anterior - Lucas Santiago 22.01.09
    If Posicao > 1 Then
        Adodc1.Recordset.Bookmark = Posicao - 1
    End If

    Exit Sub

RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub
'sair do formulario
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
'quando recebe o focu
Private Sub MskPlcoAplicacao_GotFocus()
    subSelecionaMSK MskPlcoAplicacao
End Sub
'quando perder o focu
Private Sub MskPlcoAplicacao_LostFocus()
    If MskPlcoAplicacao.Text <> "" Then
        CboPlcoAplicacao.BoundText = MskPlcoAplicacao.Text
        If CboPlcoAplicacao.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPlcoAplicacao.Visible = True Then MskPlcoAplicacao.SetFocus
        End If
    End If
'    Dim VarLStrFormat As String
'    Dim VarLIntFormat As Integer
'    MskPlcoAplicacao.PromptInclude = False
'    If MskPlcoAplicacao.Text <> "" Then
'        MskPlcoAplicacao.Mask = pPCRmascara
'        MskPlcoAplicacao.PromptInclude = True
'        For VarLIntFormat = 0 To Len(pPCRmascara) - 1
'            VarLStrFormat = "0" & VarLStrFormat
'        Next
'        MskPlcoAplicacao.Format = VarLStrFormat
'        CboPlcoAplicacao.BoundText = Format(MskPlcoAplicacao.Text, VarLStrFormat)
'        If CboPlcoAplicacao.Text = "" Then
'            MsgBox "Não existe item do Plano de Contas com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
'        End If
'    Else
'        CboPlcoAplicacao.Text = ""
'    End If
'    MskPlcoAplicacao.PromptInclude = True
End Sub
'quando receber o focu
Private Sub MskPlcoEstoque_GotFocus()
    subSelecionaMSK MskPlcoEstoque
End Sub
'quando perder o focu
Private Sub MskPlcoEstoque_LostFocus()
    If MskPlcoEstoque.Text <> "" Then
        CboPlcoEstoque.BoundText = MskPlcoEstoque.Text
        If CboPlcoEstoque.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPlcoEstoque.Visible = True Then MskPlcoEstoque.SetFocus
        End If
    End If
'    Dim VarLStrFormat As String
'    Dim VarLIntFormat As Integer
'    MskPlcoEstoque.PromptInclude = False
'    If MskPlcoEstoque.Text <> "" Then
'        MskPlcoEstoque.Mask = pPCRmascara
'        MskPlcoEstoque.PromptInclude = True
'        For VarLIntFormat = 0 To Len(pPCRmascara) - 1
'            VarLStrFormat = "0" & VarLStrFormat
'        Next
'        MskPlcoEstoque.Format = VarLStrFormat
'        CboPlcoEstoque.BoundText = Format(MskPlcoEstoque.Text, VarLStrFormat)
'        If CboPlcoEstoque.Text = "" Then
'            MsgBox "Não existe item do Plano de Contas com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
'        End If
'    Else
'        CboPlcoEstoque.Text = ""
'    End If
'    MskPlcoEstoque.PromptInclude = True
End Sub
'ativa alteração via grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa filtro
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    CboLocalizar.BoundText = ""
    If Button = 2 Then  'Verifica se o botão da direita foi pressionado
        filtra_especial = False
        Set Formulario = TelaCategorias
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    subHabilitaBotoes
End Sub
'quando formulario for ativado
Private Sub Form_Activate()
    XGT_SQL = "SELECT * FROM ConsGENCategorias WHERE empr_cd_empresa = " & PCodEmpresa
    subrecarregadadosNV Adodc1, "", "cate_cd_Estruturado", "", XGT_SQL
    Set Formulario = TelaCategorias
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
'habilita botões
Private Sub subHabilitaBotoes()

    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdRemoverFiltro.Enabled = True
        CmdOrdem.Enabled = True
        Cmdimprimir.Enabled = True
        CboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdRemoverFiltro.Enabled = False
        CmdOrdem.Enabled = False
        Cmdimprimir.Enabled = False
        CboLocalizar.Enabled = False
    End If
    
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdRemoverFiltro.Enabled = False
    Else
       CmdRemoverFiltro.Enabled = True
    End If
End Sub
'quando carregar formulario
Private Sub Form_Load()
    Set Formulario = TelaCategorias
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaCategorias"
    
    xLocalDescricao = "Categoria"
    
    'carrega tabela principal
    XGT_SQL = "SELECT * FROM ConsGENCategorias WHERE empr_cd_empresa=" & PCodEmpresa
    subCarregaDadosNV Adodc1, "", "cate_cd_Estruturado", "", XGT_SQL
    
    'carrega tabelas auxiliares
'    XGT_SQL = "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & _
'    " and (plco_tx_recdesp='D' or plco_tx_recdesp='G' or plco_tx_recdesp='N') ORDER BY plco_cd_estruturado"
    XGT_SQL = "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & _
    " and (natu_cd_natureza=1) and plco_tx_tipo = 'A' ORDER BY plco_cd_estruturado"
    subConectarControleDadosNV DatPlcoEstoque, XGT_SQL, Estatico
    XGT_SQL = "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & _
    " and (natu_cd_natureza=4) and plco_tx_tipo = 'A' ORDER BY plco_cd_estruturado"
    subConectarControleDadosNV DatPlcoAplicacao, XGT_SQL, Estatico
    
    filtra_especial = True
    
    subHabilitaBotoes
    
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
End Sub
'quando descarregar formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaCategorias"
End Sub
