VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmEntradaMateriais 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Notas Fiscais de Compra"
   ClientHeight    =   5295
   ClientLeft      =   1665
   ClientTop       =   2805
   ClientWidth     =   9420
   ForeColor       =   &H80000011&
   Icon            =   "FrmEntradaMateriais.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   9420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdDesistir 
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
      Left            =   5040
      TabIndex        =   144
      Top             =   4875
      Width           =   1365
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
      Height          =   330
      Left            =   2850
      TabIndex        =   143
      Top             =   4875
      Width           =   1365
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   375
      Left            =   120
      Top             =   6960
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
   Begin MSAdodcLib.Adodc DatCrDestino 
      Height          =   375
      Left            =   5400
      Top             =   6960
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
   Begin MSAdodcLib.Adodc DatTipoDocumento 
      Height          =   375
      Left            =   120
      Top             =   7440
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatTipoDocumento"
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
   Begin MSAdodcLib.Adodc DatNaturezaOperacao 
      Height          =   375
      Left            =   2760
      Top             =   7440
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatNaturezaOperacao"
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
   Begin MSAdodcLib.Adodc DatAutFornecimento 
      Height          =   375
      Left            =   2760
      Top             =   6960
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatAutFornecimento"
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
   Begin MSAdodcLib.Adodc DatFabricantes 
      Height          =   375
      Left            =   120
      Top             =   7920
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatFabricantes"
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
      Height          =   375
      Left            =   2760
      Top             =   7920
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Height          =   375
      Left            =   5400
      Top             =   7440
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
   Begin MSAdodcLib.Adodc DatFornServico 
      Height          =   375
      Left            =   5400
      Top             =   7920
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatFornServico"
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
   Begin MSAdodcLib.Adodc DatTipDocFob 
      Height          =   375
      Left            =   120
      Top             =   8400
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatTipoDocumento"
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
   Begin MSAdodcLib.Adodc DatCategoria 
      Height          =   330
      Left            =   2760
      Top             =   8400
      Visible         =   0   'False
      Width           =   2505
      _ExtentX        =   4419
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
      Caption         =   "DatCategoria"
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
   Begin TabDlg.SSTab TabEntradaMateriais 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9165
      _ExtentX        =   16166
      _ExtentY        =   8281
      _Version        =   393216
      Tabs            =   6
      TabHeight       =   529
      ShowFocusRect   =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Dados da AF"
      TabPicture(0)   =   "FrmEntradaMateriais.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LblFornecedor(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "CmdLimpaFornecedor(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "CboFornecedor(0)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "CmdIncluiTodos"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "CmdExclui"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "CmdExcluiTodos"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "CmdInclui"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "FraAF"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "FraAFSelecionadas"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "PanCodEntrada"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "TxtNumAf"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "ChkNAf"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).ControlCount=   12
      TabCaption(1)   =   "Dados da &Nota"
      TabPicture(1)   =   "FrmEntradaMateriais.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "LblFornecedor(1)"
      Tab(1).Control(1)=   "CboFornecedor(1)"
      Tab(1).Control(2)=   "PanCrDestino"
      Tab(1).Control(3)=   "PanLoteFinanceiro"
      Tab(1).Control(4)=   "FraNotaFiscal"
      Tab(1).ControlCount=   5
      TabCaption(2)   =   "&Valores"
      TabPicture(2)   =   "FrmEntradaMateriais.frx":0044
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FraValoresNota"
      Tab(2).Control(1)=   "FraIcms"
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "I&tens"
      TabPicture(3)   =   "FrmEntradaMateriais.frx":0060
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "cmdExcluirItem"
      Tab(3).Control(1)=   "CmdAlterarItem"
      Tab(3).Control(2)=   "CmdInserirItem"
      Tab(3).Control(3)=   "TDBGrid1"
      Tab(3).Control(4)=   "LblValMercadoria(1)"
      Tab(3).Control(5)=   "LblVlMercadoria(1)"
      Tab(3).ControlCount=   6
      TabCaption(4)   =   "&Condições de Pagamento"
      TabPicture(4)   =   "FrmEntradaMateriais.frx":007C
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "CmdExcluirCondPag"
      Tab(4).Control(1)=   "CmdAlterarCondPag"
      Tab(4).Control(2)=   "CmdInserirCondPag"
      Tab(4).Control(3)=   "TDBGrid2"
      Tab(4).ControlCount=   4
      TabCaption(5)   =   "&Frete Fob"
      TabPicture(5)   =   "FrmEntradaMateriais.frx":0098
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "FraFreteFob"
      Tab(5).Control(1)=   "FraCondPagFob"
      Tab(5).Control(2)=   "FraIcmsFob"
      Tab(5).ControlCount=   3
      Begin Threed.SSFrame FraFreteFob 
         Height          =   2055
         Left            =   -74880
         TabIndex        =   103
         Top             =   720
         Width           =   5535
         _Version        =   65536
         _ExtentX        =   9763
         _ExtentY        =   3625
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
         Begin VB.TextBox TxtSerieFob 
            Height          =   315
            Left            =   3645
            MaxLength       =   14
            TabIndex        =   112
            Text            =   "TxtSerieFob"
            Top             =   960
            Width           =   1335
         End
         Begin VB.TextBox TxtNotaFob 
            Height          =   315
            Left            =   1485
            MaxLength       =   14
            TabIndex        =   110
            Text            =   "TxtNotaFob"
            Top             =   960
            Width           =   1455
         End
         Begin VB.OptionButton OptPFreteFob 
            Caption         =   "Pendente"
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
            Left            =   3720
            TabIndex        =   117
            Top             =   1770
            Width           =   1215
         End
         Begin VB.OptionButton OptNFreteFob 
            Caption         =   "&Sem Pendencia"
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
            Left            =   2040
            TabIndex        =   116
            Top             =   1770
            Value           =   -1  'True
            Width           =   1695
         End
         Begin MSDataListLib.DataCombo CboTipoDocFob 
            Bindings        =   "FrmEntradaMateriais.frx":00B4
            Height          =   315
            Left            =   1485
            TabIndex        =   105
            Top             =   240
            Width           =   3950
            _ExtentX        =   6959
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "tido_tx_Descricao"
            BoundColumn     =   "tido_cd_TipoDoc"
            Text            =   "CboTipoDocFob"
         End
         Begin MSDataListLib.DataCombo CboFornFob 
            Bindings        =   "FrmEntradaMateriais.frx":00CF
            Height          =   315
            Left            =   1485
            TabIndex        =   107
            Top             =   600
            Width           =   3495
            _ExtentX        =   6165
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_Fantasia"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   "CboFornFob"
         End
         Begin MSComCtl2.DTPicker DtpEmissaoFob 
            Height          =   315
            Left            =   1485
            TabIndex        =   114
            Top             =   1320
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   82837505
            CurrentDate     =   37386
         End
         Begin Threed.SSCommand CmdLimpaFornecedorFob 
            Height          =   315
            Left            =   5040
            TabIndex        =   108
            Top             =   600
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            ForeColor       =   -2147483630
            MouseIcon       =   "FrmEntradaMateriais.frx":00EC
            Picture         =   "FrmEntradaMateriais.frx":053E
         End
         Begin VB.Label LblDtemissaoFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Dt. Emissão:"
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
            Left            =   315
            TabIndex        =   113
            Top             =   1380
            Width           =   1080
         End
         Begin VB.Label LblSerieFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Série:"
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
            Left            =   3045
            TabIndex        =   111
            Top             =   1020
            Width           =   510
         End
         Begin VB.Label LblNotaFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nº da N.F.:"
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
            Left            =   420
            TabIndex        =   109
            Top             =   1020
            Width           =   975
         End
         Begin VB.Label LblFornFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Left            =   360
            TabIndex        =   106
            Top             =   660
            Width           =   1035
         End
         Begin VB.Label LblTipoDocFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipo Doc.:"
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
            Left            =   480
            TabIndex        =   104
            Top             =   300
            Width           =   915
         End
         Begin VB.Label LblSitFretoFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Situação da Nota:"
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
            TabIndex        =   115
            Top             =   1770
            Width           =   1560
         End
      End
      Begin Threed.SSFrame FraCondPagFob 
         Height          =   1815
         Left            =   -74880
         TabIndex        =   127
         Top             =   2760
         Width           =   8775
         _Version        =   65536
         _ExtentX        =   15478
         _ExtentY        =   3201
         _StockProps     =   14
         Caption         =   " Condições de Pagamento: "
         ForeColor       =   8388608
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
         Begin VB.CommandButton CmdExcluirCondPagFob 
            Caption         =   "Excl&uir"
            Height          =   375
            Left            =   7680
            TabIndex        =   131
            Top             =   1080
            Width           =   975
         End
         Begin VB.CommandButton CmdAlterarCondPagFob 
            Caption         =   "Al&terar"
            Height          =   375
            Left            =   7680
            TabIndex        =   130
            Top             =   630
            Width           =   975
         End
         Begin VB.CommandButton CmdInserirCondPagFob 
            Caption         =   "Inse&rir"
            Height          =   375
            Left            =   7680
            TabIndex        =   129
            Top             =   180
            Width           =   975
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid3 
            Height          =   1395
            Left            =   120
            TabIndex        =   128
            Top             =   300
            Width           =   7410
            _ExtentX        =   13070
            _ExtentY        =   2461
            _LayoutType     =   4
            _RowHeight      =   20
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Cód."
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Nº Parcela"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "000"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Data Vencimento"
            Columns(2).DataField=   ""
            Columns(2).NumberFormat=   "Short Date"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Valor da Parcela"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Unica"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Duplicata"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   6
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=6"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=873"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=794"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(9)=   "Column(1).Width=2514"
            Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2434"
            Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1057298"
            Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(15)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
            Splits(0)._ColumnProps(19)=   "Column(2).Width=3043"
            Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2963"
            Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049105"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=94295628"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1049106"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(3)._MinWidth=-1"
            Splits(0)._ColumnProps(37)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(38)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(39)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(40)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(41)=   "Column(4).AllowSizing=0"
            Splits(0)._ColumnProps(42)=   "Column(4)._ColStyle=1049104"
            Splits(0)._ColumnProps(43)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(44)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(45)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(46)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(47)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(48)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(49)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(50)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(51)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(52)=   "Column(5)._ColStyle=1049104"
            Splits(0)._ColumnProps(53)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(54)=   "Column(5).Order=6"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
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
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2"
            _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44"
            _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
            _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
            _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=86,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=83,.parent=44"
            _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=84,.parent=45"
            _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=85,.parent=47"
            _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=20,.parent=43,.alignment=2"
            _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
            _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
            _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
            _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=24,.parent=43,.alignment=1"
            _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
            _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
            _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
            _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=16,.parent=43"
            _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=13,.parent=44"
            _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=14,.parent=45"
            _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=15,.parent=47"
            _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=32,.parent=43,.wraptext=0"
            _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=44"
            _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=45"
            _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=47"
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
         Begin VB.Label LblNFiscalFobFin 
            BackColor       =   &H8000000C&
            Height          =   255
            Left            =   7920
            TabIndex        =   158
            Top             =   1440
            Visible         =   0   'False
            Width           =   375
         End
      End
      Begin Threed.SSFrame FraIcmsFob 
         Height          =   1830
         Left            =   -69000
         TabIndex        =   118
         Top             =   840
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5106
         _ExtentY        =   3228
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
         Begin VB.TextBox TxtVlFreteFob 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1245
            MaxLength       =   14
            TabIndex        =   120
            Text            =   "TxtVlFreteFob"
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox TxtVlBaseIcmsFob 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1245
            MaxLength       =   14
            TabIndex        =   122
            Text            =   "TxtVlBaseIcmsF"
            Top             =   680
            Width           =   1455
         End
         Begin VB.TextBox TxtPercIcmsFob 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1245
            MaxLength       =   14
            TabIndex        =   124
            Text            =   "TxtPercIcmsFob"
            Top             =   1040
            Width           =   1455
         End
         Begin VB.Label LblVlTotIcmsFob 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   1245
            TabIndex        =   126
            Top             =   1395
            Width           =   1455
         End
         Begin VB.Label LblVlFreteFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Vl. Frete:"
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
            Left            =   360
            TabIndex        =   119
            Top             =   300
            Width           =   795
         End
         Begin VB.Label LblVlIcmsFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor Icms:"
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
            Left            =   195
            TabIndex        =   125
            Top             =   1455
            Width           =   960
         End
         Begin VB.Label LblIcmsFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "% Icms:"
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
            Left            =   495
            TabIndex        =   123
            Top             =   1100
            Width           =   660
         End
         Begin VB.Label LblBaseIcmsFob 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Base Icms:"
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
            Left            =   210
            TabIndex        =   121
            Top             =   740
            Width           =   945
         End
      End
      Begin VB.CommandButton CmdExcluirCondPag 
         Caption         =   "E&xcluir"
         Height          =   375
         Left            =   -67080
         TabIndex        =   91
         Top             =   1680
         Width           =   975
      End
      Begin VB.CommandButton CmdAlterarCondPag 
         Caption         =   "A&lterar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   90
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton CmdInserirCondPag 
         Caption         =   "I&nserir"
         Height          =   375
         Left            =   -67080
         TabIndex        =   89
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton cmdExcluirItem 
         Caption         =   "&Excluir"
         Height          =   375
         Left            =   -67035
         TabIndex        =   66
         Top             =   1680
         Width           =   975
      End
      Begin VB.CommandButton CmdAlterarItem 
         Caption         =   "&Alterar"
         Height          =   375
         Left            =   -67035
         TabIndex        =   65
         Top             =   1200
         Width           =   975
      End
      Begin VB.CommandButton CmdInserirItem 
         Caption         =   "&Inserir"
         Height          =   375
         Left            =   -67035
         TabIndex        =   64
         Top             =   720
         Width           =   975
      End
      Begin VB.CheckBox ChkNAf 
         Caption         =   "Nº da Af:"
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
         Left            =   360
         TabIndex        =   1
         Top             =   840
         Value           =   2  'Grayed
         Width           =   1150
      End
      Begin VB.TextBox TxtNumAf 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         Text            =   "Text1"
         Top             =   840
         Width           =   1335
      End
      Begin Threed.SSPanel PanCodEntrada 
         Height          =   345
         Left            =   6960
         TabIndex        =   3
         Top             =   795
         Visible         =   0   'False
         Width           =   1785
         _Version        =   65536
         _ExtentX        =   3154
         _ExtentY        =   614
         _StockProps     =   15
         ForeColor       =   16711680
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.32
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   2
         BevelInner      =   2
      End
      Begin Threed.SSFrame FraAFSelecionadas 
         Height          =   2895
         Left            =   5400
         TabIndex        =   12
         Top             =   1680
         Width           =   3375
         _Version        =   65536
         _ExtentX        =   5953
         _ExtentY        =   5106
         _StockProps     =   14
         Caption         =   " AF´s Selecionadas "
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         ShadowStyle     =   1
         Begin VB.ListBox LstAfSelecionadas 
            Height          =   2400
            Left            =   120
            MultiSelect     =   2  'Extended
            Sorted          =   -1  'True
            TabIndex        =   13
            Top             =   360
            Width           =   3135
         End
      End
      Begin Threed.SSFrame FraAF 
         Height          =   2895
         Left            =   360
         TabIndex        =   6
         Top             =   1680
         Width           =   3375
         _Version        =   65536
         _ExtentX        =   5953
         _ExtentY        =   5106
         _StockProps     =   14
         Caption         =   " AF´s Pendentes"
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   2
         ShadowStyle     =   1
         Begin VB.ListBox LstAF 
            Height          =   2400
            Left            =   120
            MultiSelect     =   2  'Extended
            Sorted          =   -1  'True
            TabIndex        =   7
            Top             =   360
            Width           =   3135
         End
      End
      Begin Threed.SSCommand CmdInclui 
         Height          =   480
         Left            =   4200
         TabIndex        =   8
         Top             =   2160
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         ForeColor       =   -2147483630
         AutoSize        =   1
         Picture         =   "FrmEntradaMateriais.frx":0650
      End
      Begin Threed.SSCommand CmdExcluiTodos 
         Height          =   480
         Left            =   4200
         TabIndex        =   11
         Top             =   3960
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         ForeColor       =   -2147483630
         AutoSize        =   1
         Picture         =   "FrmEntradaMateriais.frx":0F2A
      End
      Begin Threed.SSCommand CmdExclui 
         Height          =   480
         Left            =   4200
         TabIndex        =   9
         Top             =   2760
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         ForeColor       =   -2147483630
         AutoSize        =   1
         Picture         =   "FrmEntradaMateriais.frx":1804
      End
      Begin Threed.SSCommand CmdIncluiTodos 
         Height          =   480
         Left            =   4200
         TabIndex        =   10
         Top             =   3360
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   847
         _StockProps     =   78
         ForeColor       =   -2147483630
         AutoSize        =   1
         Picture         =   "FrmEntradaMateriais.frx":20DE
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmEntradaMateriais.frx":29B8
         Height          =   315
         Index           =   0
         Left            =   1560
         TabIndex        =   5
         Top             =   1200
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_Fantasia"
         BoundColumn     =   "focl_cd_FornCli"
         Text            =   "CboFornecedor"
      End
      Begin Threed.SSFrame FraValoresNota 
         Height          =   3735
         Left            =   -74400
         TabIndex        =   43
         Top             =   825
         Width           =   3975
         _Version        =   65536
         _ExtentX        =   7011
         _ExtentY        =   6588
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
         Begin VB.TextBox TxtVlSeguro 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   315
            Left            =   2040
            TabIndex        =   48
            Text            =   "TxtVlSeguro"
            Top             =   1230
            Width           =   1815
         End
         Begin VB.TextBox TxtVlFrete 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   315
            Left            =   2040
            TabIndex        =   46
            Text            =   "TxtVlFrete"
            Top             =   735
            Width           =   1815
         End
         Begin VB.TextBox TxtVlDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2040
            TabIndex        =   52
            Text            =   "TxtVlDesconto"
            Top             =   2220
            Width           =   1815
         End
         Begin VB.TextBox TxtVlOutrasDespesas 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   315
            Left            =   2040
            TabIndex        =   50
            Text            =   "TxtVlOutrasDespesas"
            Top             =   1725
            Width           =   1815
         End
         Begin VB.CheckBox ChkFrete 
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
            Left            =   1110
            TabIndex        =   45
            Top             =   795
            Value           =   2  'Grayed
            Width           =   225
         End
         Begin VB.Label LblValIpi 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   2040
            TabIndex        =   161
            Top             =   2715
            Width           =   1815
         End
         Begin VB.Label LblValMercadoria 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Index           =   0
            Left            =   2040
            TabIndex        =   160
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label LblFrete 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Left            =   1440
            TabIndex        =   159
            Top             =   795
            Width           =   510
         End
         Begin VB.Label LblTotalNota 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Vl Total Nota Fiscal:"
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
            Left            =   195
            TabIndex        =   54
            Top             =   3270
            Width           =   1755
         End
         Begin VB.Label LblVlSeguro 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor do Seguro:"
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
            Left            =   480
            TabIndex        =   47
            Top             =   1290
            Width           =   1440
         End
         Begin VB.Label LblVlDescontos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor dos Descontos:"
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
            Left            =   120
            TabIndex        =   51
            Top             =   2280
            Width           =   1830
         End
         Begin VB.Label LblVlMercadoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor da Mercadoria:"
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
            Left            =   165
            TabIndex        =   44
            Top             =   300
            Width           =   1785
         End
         Begin VB.Label LblVlIpi 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor do IPI:"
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
            Left            =   870
            TabIndex        =   53
            Top             =   2775
            Width           =   1080
         End
         Begin VB.Label LblVlOutrasDespesas 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Left            =   435
            TabIndex        =   49
            Top             =   1785
            Width           =   1515
         End
         Begin VB.Label LblVlTotalNotaFiscal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   2040
            TabIndex        =   55
            Top             =   3210
            Width           =   1815
         End
      End
      Begin Threed.SSFrame FraIcms 
         Height          =   1575
         Left            =   -70080
         TabIndex        =   56
         Top             =   1905
         Width           =   3495
         _Version        =   65536
         _ExtentX        =   6165
         _ExtentY        =   2778
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
         Begin VB.TextBox TxtVlIcms 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1440
            TabIndex        =   60
            Text            =   "TxtVlIcms"
            Top             =   675
            Width           =   1815
         End
         Begin VB.TextBox TxtVlBaseIcms 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   315
            Left            =   1440
            TabIndex        =   58
            Text            =   "TxtVlBaseIcms"
            Top             =   200
            Width           =   1815
         End
         Begin VB.Label LblVlIcms 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "% Icms:"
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
            Left            =   735
            TabIndex        =   59
            Top             =   735
            Width           =   660
         End
         Begin VB.Label LblVlBaseIcms 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Base de Icms:"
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
            TabIndex        =   57
            Top             =   260
            Width           =   1215
         End
         Begin VB.Label LblTotalIcms 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Valor Icms:"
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
            Left            =   435
            TabIndex        =   61
            Top             =   1215
            Width           =   960
         End
         Begin VB.Label LblVlTotalIcms 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   1440
            TabIndex        =   62
            Top             =   1155
            Width           =   1815
         End
      End
      Begin Threed.SSFrame FraNotaFiscal 
         Height          =   2415
         Left            =   -74880
         TabIndex        =   16
         Top             =   1080
         Width           =   8775
         _Version        =   65536
         _ExtentX        =   15478
         _ExtentY        =   4260
         _StockProps     =   14
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   19.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ShadowStyle     =   1
         Begin VB.TextBox TxtTotNF 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   7050
            TabIndex        =   21
            Top             =   480
            Width           =   1575
         End
         Begin MSMask.MaskEdBox mskNatOperacao 
            Height          =   315
            Left            =   2400
            TabIndex        =   29
            Top             =   1920
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "9999"
            PromptChar      =   " "
         End
         Begin VB.TextBox TxtNNotaFiscal 
            Height          =   315
            Left            =   1905
            MaxLength       =   14
            TabIndex        =   18
            Text            =   "TxtNNotaFiscal"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox TxtSerie 
            Height          =   315
            Left            =   4380
            MaxLength       =   3
            TabIndex        =   20
            Text            =   "Txt"
            Top             =   480
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker DtpEmissao 
            Height          =   315
            Left            =   5865
            TabIndex        =   25
            Top             =   960
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   82837505
            CurrentDate     =   37386
         End
         Begin MSComCtl2.DTPicker DtpEntrega 
            Height          =   315
            Left            =   2400
            TabIndex        =   23
            Top             =   960
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "dd/MM/yy hh:mm:ss"
            Format          =   82837505
            CurrentDate     =   37386
         End
         Begin MSDataListLib.DataCombo CboTipoDocumento 
            Bindings        =   "FrmEntradaMateriais.frx":29D4
            Height          =   315
            Left            =   2400
            TabIndex        =   27
            Top             =   1440
            Width           =   6255
            _ExtentX        =   11033
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "tido_tx_Descricao"
            BoundColumn     =   "tido_cd_TipoDoc"
            Text            =   "CboTipoDocumento"
         End
         Begin MSDataListLib.DataCombo CboNaturezaOperacao 
            Bindings        =   "FrmEntradaMateriais.frx":29F3
            Height          =   315
            Left            =   3000
            TabIndex        =   30
            Top             =   1920
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "naop_tx_Generico"
            BoundColumn     =   "naop_cd_CodigoReceita"
            Text            =   "CboNaturezaOperacao"
         End
         Begin Threed.SSCommand CmdLimpaNatOperacao 
            Height          =   315
            Left            =   8280
            TabIndex        =   31
            Top             =   1920
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            ForeColor       =   -2147483630
            MouseIcon       =   "FrmEntradaMateriais.frx":2A15
            Picture         =   "FrmEntradaMateriais.frx":2E67
         End
         Begin VB.Label LblTotNF 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Total da NF:"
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
            Left            =   5730
            TabIndex        =   164
            Top             =   510
            Width           =   1245
         End
         Begin VB.Label LblNatOperacao 
            Alignment       =   1  'Right Justify
            Caption         =   "Natureza da Operação:"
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
            Left            =   240
            TabIndex        =   28
            Top             =   1980
            Width           =   2055
         End
         Begin VB.Label LblTipoDocumento 
            Alignment       =   1  'Right Justify
            Caption         =   "Tipo Documento:"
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
            Left            =   120
            TabIndex        =   26
            Top             =   1500
            Width           =   2175
         End
         Begin VB.Label LblSerie 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Série:"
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
            Left            =   3570
            TabIndex        =   19
            Top             =   510
            Width           =   735
         End
         Begin VB.Label LblEmissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Data de Emissão:"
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
            Left            =   4215
            TabIndex        =   24
            Top             =   1020
            Width           =   1500
         End
         Begin VB.Label LblNNotaFiscal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000004&
            Caption         =   "Nº da Nota Fiscal:"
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
            Left            =   225
            TabIndex        =   17
            Top             =   510
            Width           =   1650
         End
         Begin VB.Label LblEntrega 
            Alignment       =   1  'Right Justify
            Caption         =   "Data de Entrega:"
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
            Left            =   120
            TabIndex        =   22
            Top             =   1020
            Width           =   2175
         End
      End
      Begin Threed.SSPanel PanLoteFinanceiro 
         Height          =   450
         Left            =   -74880
         TabIndex        =   37
         Top             =   4155
         Width           =   8775
         _Version        =   65536
         _ExtentX        =   15478
         _ExtentY        =   794
         _StockProps     =   15
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptPendente 
            Caption         =   "Pendente"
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
            Left            =   7440
            TabIndex        =   42
            Top             =   120
            Width           =   1215
         End
         Begin VB.OptionButton OptNormal 
            Caption         =   "Sem Pendencia"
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
            Left            =   5760
            TabIndex        =   41
            Top             =   120
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.Label LblSituacao 
            Alignment       =   1  'Right Justify
            Caption         =   "Situação da Nota:"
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
            Left            =   3960
            TabIndex        =   40
            Top             =   120
            Width           =   1665
         End
         Begin VB.Label lblNotaFiscalFin 
            BackColor       =   &H8000000C&
            Height          =   255
            Left            =   120
            TabIndex        =   157
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label LblNumLoteFinanceiro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   2400
            TabIndex        =   39
            Top             =   60
            Width           =   1455
         End
         Begin VB.Label LblNLoteFinanceiro 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Lote Financeiro:"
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
            Left            =   630
            TabIndex        =   38
            Top             =   120
            Width           =   1665
         End
      End
      Begin Threed.SSPanel PanCrDestino 
         Height          =   450
         Left            =   -74880
         TabIndex        =   32
         Top             =   3600
         Width           =   8775
         _Version        =   65536
         _ExtentX        =   15478
         _ExtentY        =   794
         _StockProps     =   15
         ForeColor       =   -2147483630
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSDataListLib.DataCombo CboCrDestino 
            Bindings        =   "FrmEntradaMateriais.frx":2F79
            Height          =   315
            Left            =   3960
            TabIndex        =   35
            Top             =   60
            Width           =   4215
            _ExtentX        =   7435
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "cere_tx_Descricao"
            BoundColumn     =   "cere_cd_estruturado"
            Text            =   "CboCrDestino"
         End
         Begin MSMask.MaskEdBox MskCrDestino 
            Height          =   315
            Left            =   2400
            TabIndex        =   34
            Top             =   60
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   8
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimpaCrDestino 
            Height          =   315
            Left            =   8280
            TabIndex        =   36
            Top             =   60
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            ForeColor       =   -2147483630
            MouseIcon       =   "FrmEntradaMateriais.frx":2F94
            Picture         =   "FrmEntradaMateriais.frx":33E6
         End
         Begin VB.Label LblCrDestino 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro de Custo Destino:"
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
            TabIndex        =   33
            Top             =   120
            Width           =   2145
         End
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid2 
         Height          =   3885
         Left            =   -74880
         TabIndex        =   88
         Top             =   720
         Width           =   7650
         _ExtentX        =   13494
         _ExtentY        =   6853
         _LayoutType     =   4
         _RowHeight      =   20
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Cód."
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Nº Parcela"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "000"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Data Vencimento"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Short Date"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Valor da Parcela"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Unica"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Duplicata"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   6
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=6"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=900"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=820"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=24540316"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=1905"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1826"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1057298"
         Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(15)=   "Column(1).FetchStyle=1"
         Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
         Splits(0)._ColumnProps(19)=   "Column(2).Width=3175"
         Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=3096"
         Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049105"
         Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
         Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=94295628"
         Splits(0)._ColumnProps(28)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1049106"
         Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
         Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(36)=   "Column(3)._MinWidth=-1"
         Splits(0)._ColumnProps(37)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(38)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(40)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(41)=   "Column(4).AllowSizing=0"
         Splits(0)._ColumnProps(42)=   "Column(4)._ColStyle=1049104"
         Splits(0)._ColumnProps(43)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(44)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(45)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(46)=   "Column(4).AllowFocus=0"
         Splits(0)._ColumnProps(47)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(48)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(49)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(50)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(51)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(52)=   "Column(5)._ColStyle=1049104"
         Splits(0)._ColumnProps(53)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(54)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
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
         _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2"
         _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44"
         _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=86,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=83,.parent=44"
         _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=84,.parent=45"
         _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=85,.parent=47"
         _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=20,.parent=43,.alignment=2"
         _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
         _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
         _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
         _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=24,.parent=43,.alignment=1"
         _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
         _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
         _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
         _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=16,.parent=43"
         _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=13,.parent=44"
         _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=14,.parent=45"
         _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=15,.parent=47"
         _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=32,.parent=43,.wraptext=0"
         _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=44"
         _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=45"
         _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=47"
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
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   3450
         Left            =   -74910
         TabIndex        =   63
         Top             =   720
         Width           =   7830
         _ExtentX        =   13811
         _ExtentY        =   6085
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
         Columns(2).Caption=   "Fabricante"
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
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Vl Unit."
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Vl Ipi"
         Columns(6).DataField=   ""
         Columns(6).NumberFormat=   "Standard"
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
         Columns(16)._VlistStyle=   0
         Columns(16)._MaxComboItems=   5
         Columns(16).Caption=   "QtdOriginal"
         Columns(16).DataField=   ""
         Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(17)._VlistStyle=   0
         Columns(17)._MaxComboItems=   5
         Columns(17).Caption=   "ValOriginal"
         Columns(17).DataField=   ""
         Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(18)._VlistStyle=   0
         Columns(18)._MaxComboItems=   5
         Columns(18).Caption=   "Remessa"
         Columns(18).DataField=   ""
         Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(19)._VlistStyle=   0
         Columns(19)._MaxComboItems=   5
         Columns(19).Caption=   "Nº NF Remessa"
         Columns(19).DataField=   ""
         Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   20
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=20"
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
         Splits(0)._ColumnProps(47)=   "Column(5).Width=1588"
         Splits(0)._ColumnProps(48)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(49)=   "Column(5)._WidthInPix=1508"
         Splits(0)._ColumnProps(50)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(51)=   "Column(5)._ColStyle=1057298"
         Splits(0)._ColumnProps(52)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(53)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(54)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(55)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(56)=   "Column(6).Width=1349"
         Splits(0)._ColumnProps(57)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(6)._WidthInPix=1270"
         Splits(0)._ColumnProps(59)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(60)=   "Column(6)._ColStyle=1049106"
         Splits(0)._ColumnProps(61)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(62)=   "Column(6).FetchStyle=1"
         Splits(0)._ColumnProps(63)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(64)=   "Column(7).Width=635"
         Splits(0)._ColumnProps(65)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(66)=   "Column(7)._WidthInPix=556"
         Splits(0)._ColumnProps(67)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(68)=   "Column(7).AllowSizing=0"
         Splits(0)._ColumnProps(69)=   "Column(7)._ColStyle=1049104"
         Splits(0)._ColumnProps(70)=   "Column(7).Visible=0"
         Splits(0)._ColumnProps(71)=   "Column(7).AllowFocus=0"
         Splits(0)._ColumnProps(72)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(73)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(74)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(75)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(76)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(77)=   "Column(8).AllowSizing=0"
         Splits(0)._ColumnProps(78)=   "Column(8)._ColStyle=1049104"
         Splits(0)._ColumnProps(79)=   "Column(8).Visible=0"
         Splits(0)._ColumnProps(80)=   "Column(8).AllowFocus=0"
         Splits(0)._ColumnProps(81)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(82)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(83)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(84)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(85)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(86)=   "Column(9).AllowSizing=0"
         Splits(0)._ColumnProps(87)=   "Column(9)._ColStyle=1049104"
         Splits(0)._ColumnProps(88)=   "Column(9).Visible=0"
         Splits(0)._ColumnProps(89)=   "Column(9).AllowFocus=0"
         Splits(0)._ColumnProps(90)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(91)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(92)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(93)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(94)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(95)=   "Column(10).AllowSizing=0"
         Splits(0)._ColumnProps(96)=   "Column(10)._ColStyle=1049104"
         Splits(0)._ColumnProps(97)=   "Column(10).Visible=0"
         Splits(0)._ColumnProps(98)=   "Column(10).AllowFocus=0"
         Splits(0)._ColumnProps(99)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(100)=   "Column(10)._MinWidth=93240864"
         Splits(0)._ColumnProps(101)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(102)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(103)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(104)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(105)=   "Column(11).AllowSizing=0"
         Splits(0)._ColumnProps(106)=   "Column(11)._ColStyle=1049104"
         Splits(0)._ColumnProps(107)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(108)=   "Column(11).AllowFocus=0"
         Splits(0)._ColumnProps(109)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(110)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(111)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(112)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(113)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(114)=   "Column(12).AllowSizing=0"
         Splits(0)._ColumnProps(115)=   "Column(12)._ColStyle=1049104"
         Splits(0)._ColumnProps(116)=   "Column(12).Visible=0"
         Splits(0)._ColumnProps(117)=   "Column(12).AllowFocus=0"
         Splits(0)._ColumnProps(118)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(119)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(120)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(121)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(122)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(123)=   "Column(13).AllowSizing=0"
         Splits(0)._ColumnProps(124)=   "Column(13)._ColStyle=1049104"
         Splits(0)._ColumnProps(125)=   "Column(13).Visible=0"
         Splits(0)._ColumnProps(126)=   "Column(13).AllowFocus=0"
         Splits(0)._ColumnProps(127)=   "Column(13).Order=14"
         Splits(0)._ColumnProps(128)=   "Column(14).Width=2725"
         Splits(0)._ColumnProps(129)=   "Column(14).DividerColor=0"
         Splits(0)._ColumnProps(130)=   "Column(14)._WidthInPix=2646"
         Splits(0)._ColumnProps(131)=   "Column(14)._EditAlways=0"
         Splits(0)._ColumnProps(132)=   "Column(14).AllowSizing=0"
         Splits(0)._ColumnProps(133)=   "Column(14)._ColStyle=1049104"
         Splits(0)._ColumnProps(134)=   "Column(14).Visible=0"
         Splits(0)._ColumnProps(135)=   "Column(14).AllowFocus=0"
         Splits(0)._ColumnProps(136)=   "Column(14).Order=15"
         Splits(0)._ColumnProps(137)=   "Column(15).Width=2090"
         Splits(0)._ColumnProps(138)=   "Column(15).DividerColor=0"
         Splits(0)._ColumnProps(139)=   "Column(15)._WidthInPix=2011"
         Splits(0)._ColumnProps(140)=   "Column(15)._EditAlways=0"
         Splits(0)._ColumnProps(141)=   "Column(15).AllowSizing=0"
         Splits(0)._ColumnProps(142)=   "Column(15)._ColStyle=1049106"
         Splits(0)._ColumnProps(143)=   "Column(15).Visible=0"
         Splits(0)._ColumnProps(144)=   "Column(15).FetchStyle=1"
         Splits(0)._ColumnProps(145)=   "Column(15).AllowFocus=0"
         Splits(0)._ColumnProps(146)=   "Column(15).Order=16"
         Splits(0)._ColumnProps(147)=   "Column(16).Width=2725"
         Splits(0)._ColumnProps(148)=   "Column(16).DividerColor=0"
         Splits(0)._ColumnProps(149)=   "Column(16)._WidthInPix=2646"
         Splits(0)._ColumnProps(150)=   "Column(16)._EditAlways=0"
         Splits(0)._ColumnProps(151)=   "Column(16)._ColStyle=1049104"
         Splits(0)._ColumnProps(152)=   "Column(16).Visible=0"
         Splits(0)._ColumnProps(153)=   "Column(16).WrapText=1"
         Splits(0)._ColumnProps(154)=   "Column(16).Order=17"
         Splits(0)._ColumnProps(155)=   "Column(17).Width=2725"
         Splits(0)._ColumnProps(156)=   "Column(17).DividerColor=0"
         Splits(0)._ColumnProps(157)=   "Column(17)._WidthInPix=2646"
         Splits(0)._ColumnProps(158)=   "Column(17)._EditAlways=0"
         Splits(0)._ColumnProps(159)=   "Column(17)._ColStyle=1049104"
         Splits(0)._ColumnProps(160)=   "Column(17).Visible=0"
         Splits(0)._ColumnProps(161)=   "Column(17).WrapText=1"
         Splits(0)._ColumnProps(162)=   "Column(17).Order=18"
         Splits(0)._ColumnProps(163)=   "Column(18).Width=1931"
         Splits(0)._ColumnProps(164)=   "Column(18).DividerColor=0"
         Splits(0)._ColumnProps(165)=   "Column(18)._WidthInPix=1852"
         Splits(0)._ColumnProps(166)=   "Column(18)._EditAlways=0"
         Splits(0)._ColumnProps(167)=   "Column(18)._ColStyle=1049106"
         Splits(0)._ColumnProps(168)=   "Column(18).Visible=0"
         Splits(0)._ColumnProps(169)=   "Column(18).WrapText=1"
         Splits(0)._ColumnProps(170)=   "Column(18).Order=19"
         Splits(0)._ColumnProps(171)=   "Column(19).Width=1905"
         Splits(0)._ColumnProps(172)=   "Column(19).DividerColor=0"
         Splits(0)._ColumnProps(173)=   "Column(19)._WidthInPix=1826"
         Splits(0)._ColumnProps(174)=   "Column(19)._EditAlways=0"
         Splits(0)._ColumnProps(175)=   "Column(19)._ColStyle=1049106"
         Splits(0)._ColumnProps(176)=   "Column(19).Visible=0"
         Splits(0)._ColumnProps(177)=   "Column(19).WrapText=1"
         Splits(0)._ColumnProps(178)=   "Column(19).Order=20"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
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
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.bold=0,.fontsize=825"
         _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.alignment=2"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=-1,.fontsize=825"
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
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41,.alignment=2"
         _StyleDefs(23)  =   ":id=11,.borderColor=&H80000005&"
         _StyleDefs(24)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(25)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(26)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(27)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(28)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(29)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(30)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(31)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(32)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(33)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(34)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(35)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(36)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(37)  =   "Splits(0).Columns(0).Style:id=20,.parent=43,.alignment=2"
         _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=24,.parent=43"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=21,.parent=44"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=22,.parent=45"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=23,.parent=47"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=58,.parent=43"
         _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44"
         _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=86,.parent=43,.alignment=2,.locked=-1"
         _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=83,.parent=44"
         _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=84,.parent=45"
         _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=85,.parent=47"
         _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=90,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(54)  =   "Splits(0).Columns(4).HeadingStyle:id=87,.parent=44"
         _StyleDefs(55)  =   "Splits(0).Columns(4).FooterStyle:id=88,.parent=45"
         _StyleDefs(56)  =   "Splits(0).Columns(4).EditorStyle:id=89,.parent=47"
         _StyleDefs(57)  =   "Splits(0).Columns(5).Style:id=94,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(58)  =   "Splits(0).Columns(5).HeadingStyle:id=91,.parent=44"
         _StyleDefs(59)  =   "Splits(0).Columns(5).FooterStyle:id=92,.parent=45"
         _StyleDefs(60)  =   "Splits(0).Columns(5).EditorStyle:id=93,.parent=47"
         _StyleDefs(61)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1"
         _StyleDefs(62)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
         _StyleDefs(63)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
         _StyleDefs(64)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
         _StyleDefs(65)  =   "Splits(0).Columns(7).Style:id=32,.parent=43,.wraptext=0"
         _StyleDefs(66)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=44"
         _StyleDefs(67)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=45"
         _StyleDefs(68)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=47"
         _StyleDefs(69)  =   "Splits(0).Columns(8).Style:id=74,.parent=43,.wraptext=0"
         _StyleDefs(70)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=44"
         _StyleDefs(71)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=45"
         _StyleDefs(72)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=47"
         _StyleDefs(73)  =   "Splits(0).Columns(9).Style:id=78,.parent=43,.wraptext=0"
         _StyleDefs(74)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=44"
         _StyleDefs(75)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=45"
         _StyleDefs(76)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=47"
         _StyleDefs(77)  =   "Splits(0).Columns(10).Style:id=16,.parent=43,.wraptext=0"
         _StyleDefs(78)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
         _StyleDefs(79)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
         _StyleDefs(80)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
         _StyleDefs(81)  =   "Splits(0).Columns(11).Style:id=62,.parent=43,.wraptext=0"
         _StyleDefs(82)  =   "Splits(0).Columns(11).HeadingStyle:id=59,.parent=44"
         _StyleDefs(83)  =   "Splits(0).Columns(11).FooterStyle:id=60,.parent=45"
         _StyleDefs(84)  =   "Splits(0).Columns(11).EditorStyle:id=61,.parent=47"
         _StyleDefs(85)  =   "Splits(0).Columns(12).Style:id=66,.parent=43,.wraptext=0"
         _StyleDefs(86)  =   "Splits(0).Columns(12).HeadingStyle:id=63,.parent=44"
         _StyleDefs(87)  =   "Splits(0).Columns(12).FooterStyle:id=64,.parent=45"
         _StyleDefs(88)  =   "Splits(0).Columns(12).EditorStyle:id=65,.parent=47"
         _StyleDefs(89)  =   "Splits(0).Columns(13).Style:id=70,.parent=43,.wraptext=0"
         _StyleDefs(90)  =   "Splits(0).Columns(13).HeadingStyle:id=67,.parent=44"
         _StyleDefs(91)  =   "Splits(0).Columns(13).FooterStyle:id=68,.parent=45"
         _StyleDefs(92)  =   "Splits(0).Columns(13).EditorStyle:id=69,.parent=47"
         _StyleDefs(93)  =   "Splits(0).Columns(14).Style:id=82,.parent=43,.wraptext=0"
         _StyleDefs(94)  =   "Splits(0).Columns(14).HeadingStyle:id=79,.parent=44"
         _StyleDefs(95)  =   "Splits(0).Columns(14).FooterStyle:id=80,.parent=45"
         _StyleDefs(96)  =   "Splits(0).Columns(14).EditorStyle:id=81,.parent=47"
         _StyleDefs(97)  =   "Splits(0).Columns(15).Style:id=98,.parent=43,.alignment=1,.wraptext=0"
         _StyleDefs(98)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=44"
         _StyleDefs(99)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=45"
         _StyleDefs(100) =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=47"
         _StyleDefs(101) =   "Splits(0).Columns(16).Style:id=102,.parent=43"
         _StyleDefs(102) =   "Splits(0).Columns(16).HeadingStyle:id=99,.parent=44"
         _StyleDefs(103) =   "Splits(0).Columns(16).FooterStyle:id=100,.parent=45"
         _StyleDefs(104) =   "Splits(0).Columns(16).EditorStyle:id=101,.parent=47"
         _StyleDefs(105) =   "Splits(0).Columns(17).Style:id=106,.parent=43"
         _StyleDefs(106) =   "Splits(0).Columns(17).HeadingStyle:id=103,.parent=44"
         _StyleDefs(107) =   "Splits(0).Columns(17).FooterStyle:id=104,.parent=45"
         _StyleDefs(108) =   "Splits(0).Columns(17).EditorStyle:id=105,.parent=47"
         _StyleDefs(109) =   "Splits(0).Columns(18).Style:id=110,.parent=43,.alignment=1"
         _StyleDefs(110) =   "Splits(0).Columns(18).HeadingStyle:id=107,.parent=44"
         _StyleDefs(111) =   "Splits(0).Columns(18).FooterStyle:id=108,.parent=45"
         _StyleDefs(112) =   "Splits(0).Columns(18).EditorStyle:id=109,.parent=47"
         _StyleDefs(113) =   "Splits(0).Columns(19).Style:id=114,.parent=43,.alignment=1"
         _StyleDefs(114) =   "Splits(0).Columns(19).HeadingStyle:id=111,.parent=44"
         _StyleDefs(115) =   "Splits(0).Columns(19).FooterStyle:id=112,.parent=45"
         _StyleDefs(116) =   "Splits(0).Columns(19).EditorStyle:id=113,.parent=47"
         _StyleDefs(117) =   "Named:id=33:Normal"
         _StyleDefs(118) =   ":id=33,.parent=0"
         _StyleDefs(119) =   "Named:id=34:Heading"
         _StyleDefs(120) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(121) =   ":id=34,.wraptext=-1"
         _StyleDefs(122) =   "Named:id=35:Footing"
         _StyleDefs(123) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(124) =   "Named:id=36:Selected"
         _StyleDefs(125) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(126) =   "Named:id=37:Caption"
         _StyleDefs(127) =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(128) =   "Named:id=38:HighlightRow"
         _StyleDefs(129) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(130) =   "Named:id=39:EvenRow"
         _StyleDefs(131) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(132) =   "Named:id=40:OddRow"
         _StyleDefs(133) =   ":id=40,.parent=33"
         _StyleDefs(134) =   "Named:id=41:RecordSelector"
         _StyleDefs(135) =   ":id=41,.parent=34"
         _StyleDefs(136) =   "Named:id=42:FilterBar"
         _StyleDefs(137) =   ":id=42,.parent=33"
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmEntradaMateriais.frx":34F8
         Height          =   315
         Index           =   1
         Left            =   -73320
         TabIndex        =   15
         Top             =   750
         Width           =   7215
         _ExtentX        =   12726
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
         Index           =   0
         Left            =   8400
         TabIndex        =   163
         Top             =   1200
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         ForeColor       =   -2147483630
         MouseIcon       =   "FrmEntradaMateriais.frx":3514
         Picture         =   "FrmEntradaMateriais.frx":3966
      End
      Begin VB.Label LblValMercadoria 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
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
         Index           =   1
         Left            =   -72960
         TabIndex        =   162
         Top             =   4250
         Width           =   1815
      End
      Begin VB.Label LblVlMercadoria 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor da Mercadoria:"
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
         Index           =   1
         Left            =   -74835
         TabIndex        =   87
         Top             =   4310
         Width           =   1785
      End
      Begin VB.Label LblFornecedor 
         BackColor       =   &H80000004&
         Caption         =   " Fornecedor:"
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
         Index           =   1
         Left            =   -74520
         TabIndex        =   14
         Top             =   810
         Width           =   1215
      End
      Begin VB.Label LblFornecedor 
         Caption         =   " Fornecedor:"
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
         Left            =   360
         TabIndex        =   4
         Top             =   1260
         Width           =   1215
      End
   End
   Begin Threed.SSPanel PanCadItem 
      Height          =   2460
      Left            =   240
      TabIndex        =   67
      Top             =   2040
      Visible         =   0   'False
      Width           =   8715
      _Version        =   65536
      _ExtentX        =   15372
      _ExtentY        =   4339
      _StockProps     =   15
      Caption         =   " Material"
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
      Begin VB.TextBox TxtPercIPIitem 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6960
         TabIndex        =   82
         Text            =   "TxtPercIPIitem"
         Top             =   1320
         Width           =   1575
      End
      Begin VB.TextBox TxtVlUnitarioItem 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1680
         TabIndex        =   81
         Text            =   "TxtVlUnitarioItem"
         Top             =   2040
         Width           =   1575
      End
      Begin VB.TextBox TxtVlQuantidadeItem 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1680
         TabIndex        =   79
         Text            =   "TxtVlQuantidadeItem"
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox TxtVlIpiItem 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6960
         TabIndex        =   84
         Text            =   "TxtVlIpiItem"
         Top             =   1680
         Width           =   1575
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
         Left            =   6240
         TabIndex        =   85
         Top             =   2040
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
         Left            =   7440
         TabIndex        =   86
         Top             =   2040
         Width           =   1140
      End
      Begin MSDataListLib.DataCombo CboFabricante 
         Bindings        =   "FrmEntradaMateriais.frx":3A78
         Height          =   330
         Left            =   1680
         TabIndex        =   74
         Top             =   960
         Width           =   6435
         _ExtentX        =   11351
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "fabr_tx_Fabricante"
         BoundColumn     =   "fabr_cd_Codigo"
         Text            =   "CboFabricante"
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
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmEntradaMateriais.frx":3A95
         Height          =   330
         Left            =   1680
         TabIndex        =   77
         Top             =   1320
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
      Begin Threed.SSCommand cmdLimpaFabricante 
         Height          =   315
         Left            =   8160
         TabIndex        =   75
         Top             =   960
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         ForeColor       =   -2147483630
         MouseIcon       =   "FrmEntradaMateriais.frx":3ABA
         Picture         =   "FrmEntradaMateriais.frx":3F0C
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   68
         Top             =   300
         Width           =   8475
         _Version        =   65536
         _ExtentX        =   14949
         _ExtentY        =   952
         _StockProps     =   15
         ForeColor       =   -2147483630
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
            Bindings        =   "FrmEntradaMateriais.frx":401E
            Height          =   330
            Left            =   1920
            TabIndex        =   71
            Top             =   120
            Width           =   6060
            _ExtentX        =   10689
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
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
            TabIndex        =   70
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
            Left            =   8040
            TabIndex        =   72
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            ForeColor       =   -2147483630
            MouseIcon       =   "FrmEntradaMateriais.frx":4039
            Picture         =   "FrmEntradaMateriais.frx":448B
         End
         Begin VB.Label LblCodMaterial 
            Alignment       =   1  'Right Justify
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
            Height          =   210
            Left            =   105
            TabIndex        =   69
            Top             =   165
            Width           =   765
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
            TabIndex        =   156
            Top             =   555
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
            TabIndex        =   155
            Top             =   555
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
            TabIndex        =   154
            Top             =   861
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
            TabIndex        =   153
            Top             =   861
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
            TabIndex        =   152
            Top             =   1167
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
            TabIndex        =   151
            Top             =   1167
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
            TabIndex        =   150
            Top             =   1473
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
            TabIndex        =   149
            Top             =   1473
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
            TabIndex        =   148
            Top             =   1779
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
            TabIndex        =   147
            Top             =   1779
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
            TabIndex        =   146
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
            Index           =   5
            Left            =   960
            TabIndex        =   145
            Top             =   2085
            Width           =   5325
         End
      End
      Begin VB.Label LblPercIPI 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "% do IPI:"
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
         Left            =   5640
         TabIndex        =   165
         Top             =   1440
         Width           =   1245
      End
      Begin VB.Label LblVlIpiItem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Vl. do IPI:"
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
         Left            =   5640
         TabIndex        =   83
         Top             =   1725
         Width           =   1245
      End
      Begin VB.Label LblQuantidadeItem 
         Alignment       =   1  'Right Justify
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
         Height          =   210
         Left            =   120
         TabIndex        =   78
         Top             =   1725
         Width           =   1485
      End
      Begin VB.Label LblVlUnitarioItem 
         Alignment       =   1  'Right Justify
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
         Height          =   210
         Left            =   360
         TabIndex        =   80
         Top             =   2085
         Width           =   1245
      End
      Begin VB.Label LblUnidadeFornecimentoItem 
         Alignment       =   1  'Right Justify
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
         Height          =   210
         Left            =   120
         TabIndex        =   76
         Top             =   1365
         Width           =   1485
      End
      Begin VB.Label LblFabricante 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Fabricante:"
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
         Left            =   120
         TabIndex        =   73
         Top             =   1020
         Width           =   1485
      End
   End
   Begin Threed.SSPanel PanCondPagFob 
      Height          =   2400
      Left            =   1080
      TabIndex        =   132
      Top             =   360
      Visible         =   0   'False
      Width           =   5820
      _Version        =   65536
      _ExtentX        =   10266
      _ExtentY        =   4233
      _StockProps     =   15
      Caption         =   " Parcela de Pagamento - Frete Fob"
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
      Begin VB.CommandButton CmdSairFob 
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
         Left            =   4560
         TabIndex        =   142
         Top             =   1920
         Width           =   1140
      End
      Begin VB.CommandButton CmdConfirmaFob 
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
         Left            =   3360
         TabIndex        =   141
         Top             =   1920
         Width           =   1140
      End
      Begin VB.TextBox TxtVlParcFob 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         TabIndex        =   140
         Text            =   "Text1"
         Top             =   1440
         Width           =   2175
      End
      Begin VB.CheckBox ChkUnicaFob 
         BackColor       =   &H00E0E0E0&
         Caption         =   " Nº Parcelas:"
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
         Left            =   720
         TabIndex        =   135
         Top             =   780
         Visible         =   0   'False
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker DtpDtVencFob 
         Height          =   315
         Left            =   2280
         TabIndex        =   138
         Top             =   1080
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   82837505
         CurrentDate     =   37391
      End
      Begin VB.Label LblDtVencFob 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Data de Vencimento:"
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
         Left            =   375
         TabIndex        =   137
         Top             =   1140
         Width           =   1800
      End
      Begin VB.Label LblVlParcFob 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor da Parcela:"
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
         Left            =   690
         TabIndex        =   139
         Top             =   1500
         Width           =   1485
      End
      Begin VB.Label LblTotPagFob 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Total a Pagar:"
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
         Left            =   480
         TabIndex        =   133
         Top             =   360
         Width           =   1725
      End
      Begin VB.Label LblVlTotPagFob 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   2280
         TabIndex        =   134
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label LblNumParcelaFob 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   2280
         TabIndex        =   136
         Top             =   720
         Visible         =   0   'False
         Width           =   1815
      End
   End
   Begin Threed.SSPanel PanCadCondPag 
      Height          =   2400
      Left            =   1200
      TabIndex        =   92
      Top             =   240
      Visible         =   0   'False
      Width           =   5820
      _Version        =   65536
      _ExtentX        =   10266
      _ExtentY        =   4233
      _StockProps     =   15
      Caption         =   " Parcela de Pagamento"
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
      Begin VB.CommandButton CmdSairCondPag 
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
         Left            =   4560
         TabIndex        =   102
         Top             =   1920
         Width           =   1140
      End
      Begin VB.CommandButton CmdConfirmaCondPag 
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
         Left            =   3360
         TabIndex        =   101
         Top             =   1920
         Width           =   1140
      End
      Begin VB.TextBox TxtVlParcela 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         TabIndex        =   100
         Text            =   "Text1"
         Top             =   1440
         Width           =   2175
      End
      Begin VB.CheckBox ChkUnica 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nº da Parcela:"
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
         TabIndex        =   95
         Top             =   780
         Visible         =   0   'False
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker DtpDtVencimento 
         Height          =   315
         Left            =   2280
         TabIndex        =   98
         Top             =   1080
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   82837505
         CurrentDate     =   37391
      End
      Begin VB.Label LblDtVencimento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Data de Vencimento:"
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
         Left            =   375
         TabIndex        =   97
         Top             =   1140
         Width           =   1800
      End
      Begin VB.Label LblVlParcela 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor da Parcela:"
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
         Left            =   690
         TabIndex        =   99
         Top             =   1500
         Width           =   1485
      End
      Begin VB.Label LblToTNota 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Total a Pagar:"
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
         Left            =   450
         TabIndex        =   93
         Top             =   420
         Width           =   1725
      End
      Begin VB.Label LblVlTotNotaCondPag 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   2280
         TabIndex        =   94
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label LblNParcela 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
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
         Left            =   2280
         TabIndex        =   96
         Top             =   720
         Visible         =   0   'False
         Width           =   1815
      End
   End
   Begin ComctlLib.ImageList ImgIcones 
      Left            =   8040
      Top             =   6960
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   9
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":459D
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":48B7
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":4BD1
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":4EEB
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":5205
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":551F
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":5839
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":5B53
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "FrmEntradaMateriais.frx":5E6D
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FrmEntradaMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public XFT_CODALMOXARIFADO  As String           'ALMOXARIFADO ATIVO
Public XFT_ESTOQUEENTRADA   As String           'CODIGO DO MOVIMENTO 1-Normal, 2-Doação, 3-Remessa Consignação, 4-Devolução CC, 5-Transferencia, 7-Fatura Consignação, 0-Ajuste de Inventário
Dim XFL_CODIGOENTRADA       As Long             'Armazena a chave
Dim XFO_ENTRADAMATERIAIS    As ADODB.Recordset  'Objeto de banco de dados
Dim VFX_ITENS               As New XArrayDB     'Vetor de Grid de Itens de Materiais
Dim VFX_CONDPAGAMENTO       As New XArrayDB     'vetor das condições de Pagamento
Dim VFX_CONDPAGFOB          As New XArrayDB     'vetor das condições de Pagamento Fob
Dim XFT_ITENSMATERIAIS      As String           'I-Inserir, A-Alterar, E-Excluir
Dim XFT_CONDPAGAMENTO       As String           'I-Inserir, A-Alterar, E-Excluir
Dim XFT_CONDPAGFOB          As String           'I-Inserir, A-Alterar, E-Excluir
Dim XFT_LISTAMATEIRAIS      As String           'Lista contendo os materiais Selecionados
Dim XFB_NUMERO              As Boolean          'Teste de consistencia de valores numericos
Dim XFT_UNIDFORNPADRAO      As String           'Unidade Padrao de Fornecimento
Dim XFF_FATOFORNPADRAO      As Double           'FATOR DE CONVERSÃO PARA UNIDADE FORNECIMENTO
Dim XFT_UNIDCONTPADRAO      As String           'Unidade Padrao DE CONTROLE
Dim XFF_FATOCONTPADRAO      As Double           'FATOR DE CONVERSÃO PARA UNIDADE CONTROLE
Dim XFF_IPI                 As Double           'Valor do Ipi do material
Dim XFB_APLICACAODIRETA     As Boolean          'Verifica se é ou não aplicação direta
Dim XFF_VLCODPAG            As Double           'VALOR ATUAL DAS COND. PAGAMENTO
Dim XFF_VLCODPAGFOB         As Double           'VALOR ATUAL DAS COND. PAGAMENTO FOB
Dim XFT_NATITEM             As String           'NATUREZA DO ITEM
Dim XFT_NOTA                As String           'NUMERO DA NF
Dim XFT_SERIE               As String           'SERIE DA NF
Dim XFT_NOTAFOB             As String           'NUMERO DA NF
Dim XFT_SERIEFOB            As String           'SERIE DA NF
Dim XFD_ULTENTRADA          As Date             'ULTIMA ENTRADA
Dim XFD_DATENTRADA          As Date             'DATA DA ENTRADA
Dim XFF_VLENTRADA           As Double           'VALOR DA MERCADORIA
Dim XFF_VLFRETEFOB          As Double           'VALOR DO FRETE FOB
Dim XFB_ITEM                As Boolean          'SE HOUVE ALTERAÇÃO NOS ITENS
Dim XFT_UNIITEM             As String           'unidade de fornecimento
Dim XLI_PARCFOB             As Integer          'QUAL O NUMERO DA PARCELA FOB
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro
Dim XFT_NOTAANT             As String           'NUMERO DA NF ANTERIOR A ALTERAÇÂO
Dim XFL_NOTAFISCAL          As Long             'Código da NF no QualiFIN

Function funProvisionaFRETE(XLT_TIPO As String) As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLB_CHECK As Boolean
    Dim XLT_INSERIRTEMP As String
    Dim XLV_CHAVETEMP As Variant
    Dim XLD_VENCIMENTO As Date
    
    XLB_PROVISIONA = True
    XLB_CHECK = True
    'As condições de pagamento devem estar preenchidas para poder contabilizar
    'Só existe Frete para compra
    If VFX_CONDPAGFOB(0, 0) <> Empty Then
        TDBGrid3.MoveFirst
        Do While Not TDBGrid3.EOF
            If CDate(TDBGrid3.Columns("Data Vencimento")) > XLD_VENCIMENTO Then
                XLD_VENCIMENTO = CDate(TDBGrid3.Columns("Data Vencimento"))
            End If
            TDBGrid3.MoveNext
            'Provisiona se for lançamento de outro mês ou
            'a diferença de dias entre a data de vencimento e entrada forem maior que
            'o limite de dias definido para provisão
        Loop
        If Month(XLD_VENCIMENTO) = Month(DtpEmissao.Value) Then
            If (XLD_VENCIMENTO - DtpEmissao.Value) < XGI_QTDDIASPROVISAO Then
                XLB_PROVISIONA = False
            End If
        End If
    Else
        XLB_PROVISIONA = False
        XLB_CHECK = False
    End If
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        DatFornServico.Recordset.Bookmark = CboFornFob.SelectedItem
        While IsNull(DatFornServico.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornServico.Recordset.Fields("plco_cd_ContaCusto") = ""
            XLV_CHAVETEMP = Chave
            If MsgBox("O fornecedor não possui Conta Passivo para provisão." _
                + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro da nota.", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
                XLB_PROVISIONA = False
                XLB_CHECK = False
                Exit Function
            End If
            Pessoa = DatFornServico.Recordset.Fields("focl_tx_Tipo")
            FornClie = DatFornServico.Recordset.Fields("focl_tx_classe")
            
            XFormForn = "FrmNotasFiscais"
            XLT_INSERIRTEMP = XInserir
            XInserir = "A"
            Chave = DatFornServico.Recordset.Fields("focl_cd_forncli")
            FrmFornecedores.TxtCgc = DatFornServico.Recordset.Fields("focl_tx_cgccpf")
            FrmFornecedores.Show 1
            XInserir = XLT_INSERIRTEMP
            Set Formulario = FrmEntradaMateriais
            'Reconectar
            XGT_SQL = DatFornServico.RecordSource
            subConectarControleDadosNV DatFornServico, XGT_SQL, Estatico
            FrmEntradaMateriais.CboFornFob.BoundText = Chave
            DatFornServico.Recordset.Bookmark = CboFornFob.SelectedItem
            'Checar se a conta foi preenchida, se não - não contabiliza
            Chave = XLV_CHAVETEMP
            If IsNull(DatFornServico.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornServico.Recordset.Fields("plco_cd_ContaCusto") = "" Then
                XLB_PROVISIONA = False
                XLB_CHECK = False
                Exit Function
            End If
        Wend
    End If
    
    If XLT_TIPO = "C" Then
        funProvisionaFRETE = XLB_CHECK
    Else
        funProvisionaFRETE = XLB_PROVISIONA
    End If
End Function
    
Function FunVerificaCategoria() As Boolean
'Verifica se existe conta associada a categoria do material escolhido
    
    Dim XLT_SQL  As String
    Dim XLO_CHECK As ADODB.Recordset
    Dim XLI_TAMANHO As Integer
    
    XLI_TAMANHO = InStr(1, XGT_MSKCATEGORIA, ".", 1)
    If XLI_TAMANHO <> 0 Then
    
    XLT_SQL = "SELECT * FROM CategoriaPlanoContas" & _
        " WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND cate_cd_categoria = " & _
        " (SELECT cate_cd_categoria FROM categorias " & _
        " WHERE cate_cd_estruturado LIKE '" & Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "%'" & _
        " AND cate_cd_UltNivel = 1)"
    Else
    XLT_SQL = "SELECT * FROM CategoriaPlanoContas" & _
        " WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND cate_cd_categoria = " & _
        " (SELECT cate_cd_categoria FROM categorias " & _
        " WHERE cate_cd_estruturado LIKE '" & DatCategoria.Recordset.Fields("cate_cd_Estruturado") & "%'" & _
        " AND cate_cd_UltNivel = 1)"
    End If
        
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        
   If Not XLO_CHECK.EOF Then
        'Se a contabilidade for base provisão e Caixa é necessário conta de estoque e aplicação
        If XGT_TIPOEXPORTACAO = "PC" Then
            If IsNull(XLO_CHECK!ctpl_cd_ContaEstoque) Or IsNull(XLO_CHECK!ctpl_cd_ContaAplicacao) Then
                FunVerificaCategoria = False
            Else
                FunVerificaCategoria = True
            End If
        'Se a contabilidade for base Caixa é necessário apenas conta de aplicação
        Else
            If IsNull(XLO_CHECK!ctpl_cd_ContaAplicacao) Then
                FunVerificaCategoria = False
            Else
                FunVerificaCategoria = True
            End If
        End If
        
    End If
    
    XLO_CHECK.Close
    
    Set XLO_CHECK = Nothing
    
End Function

Function funProvisiona(XLT_TIPO As String) As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLB_CHECK As Boolean
    Dim XLT_INSERIRTEMP As String
    Dim XLV_CHAVETEMP As Variant
    Dim XLD_VENCIMENTO As Date
    Dim XLT_MENS        As String
    
    XLB_PROVISIONA = True
    XLB_CHECK = True
    'As condições de pagamento devem estar preenchidas para poder contabilizar
    If XFT_ESTOQUEENTRADA = "1" Or XFT_ESTOQUEENTRADA = "7" Then
        If VFX_CONDPAGAMENTO(0, 0) <> Empty Then
            TDBGrid2.MoveFirst
            Do While Not TDBGrid2.EOF
                If CDate(TDBGrid2.Columns("Data Vencimento")) > XLD_VENCIMENTO Then
                    XLD_VENCIMENTO = CDate(TDBGrid2.Columns("Data Vencimento"))
                End If
                TDBGrid2.MoveNext
                'Provisiona se for lançamento de outro mês ou
                'a diferença de dias entre a data de vencimento e entrada forem maior que
                'o limite de dias definido para provisão
            Loop
            If Month(XLD_VENCIMENTO) = Month(DtpEmissao.Value) Then
                If (XLD_VENCIMENTO - DtpEmissao.Value) < XGI_QTDDIASPROVISAO Then
                    XLB_PROVISIONA = False
                End If
            End If
        Else
            XLB_PROVISIONA = False
            XLB_CHECK = False
        End If
    
    'Não contabilizar Remessa Consignação, Transferência e Entrada Isolada por Transferência
    ElseIf XFT_ESTOQUEENTRADA = "3" Or XFT_ESTOQUEENTRADA = "5" Or XFT_ESTOQUEENTRADA = "6" Then
        XLB_PROVISIONA = False
    End If
    
    If XFB_APLICACAODIRETA Then
        XLB_PROVISIONA = True
    End If
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(DtpEmissao.Value) <> "A" Then
            XLT_MENS = "Não é possível cadastrar/alterar a Nota nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
            XLB_CHECK = False
        End If
    
        datFornecedor.Recordset.Bookmark = cboFornecedor(0).SelectedItem
        While IsNull(datFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or datFornecedor.Recordset.Fields("plco_cd_ContaCusto") = ""
            XLV_CHAVETEMP = Chave
            XLT_MENS = "O fornecedor não possui Conta Passivo para provisão." _
                    + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro da nota."
            If MsgBox(XLT_MENS, vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
                XLB_PROVISIONA = False
                XLB_CHECK = False
                Exit Function
            End If
            Screen.MousePointer = vbDefault
            Pessoa = datFornecedor.Recordset.Fields("focl_tx_Tipo")
            FornClie = datFornecedor.Recordset.Fields("focl_tx_classe")
            
            XFormForn = "FrmNotasFiscais"
            XLT_INSERIRTEMP = XInserir
            XInserir = "A"
            Chave = datFornecedor.Recordset.Fields("focl_cd_forncli")
            FrmFornecedores.TxtCgc = datFornecedor.Recordset.Fields("focl_tx_cgccpf")
            FrmFornecedores.Show 1
            XInserir = XLT_INSERIRTEMP
            Set Formulario = FrmEntradaMateriais
            'Reconectar
            XGT_SQL = datFornecedor.RecordSource
            subConectarControleDadosNV datFornecedor, XGT_SQL, Estatico
            FrmEntradaMateriais.cboFornecedor(0).BoundText = Chave
            datFornecedor.Recordset.Bookmark = cboFornecedor(0).SelectedItem
            'Checar se a conta foi preenchida, se não - não contabiliza
            Chave = XLV_CHAVETEMP
            If IsNull(datFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or datFornecedor.Recordset.Fields("plco_cd_ContaCusto") = "" Then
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


Private Sub subContabilidadeFRETE()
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
    Dim XLO_CHECK           As ADODB.Recordset
    Dim XLT_SQL             As String
    Dim XLF_VLNOTA          As Double
    Dim XLF_VLNOTAIPI       As Double
    Dim XLF_VLITEM          As Double
    Dim XLF_PCITEM          As Double
    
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
        'PEGA O VALOR TOTAL DA NOTA
        If ChkFrete.Value = 1 Then
            XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlFrete.Text) + _
                          CDbl(TxtVlSeguro.Text) + CDbl(TxtVlOutrasDespesas.Text) + _
                          CDbl(LblValIpi.Caption)) - CDbl(TxtVlDesconto.Text)
        Else
            XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlSeguro.Text) + _
                          CDbl(TxtVlOutrasDespesas.Text) + CDbl(LblValIpi.Caption)) - _
                          CDbl(TxtVlDesconto.Text)
        End If
        'SELECIONA VALOR TOTAL DA NOTA MAIS IPI
        XLF_VLNOTAIPI = CDbl(LblValMercadoria(0).Caption) + CDbl(LblValIpi.Caption)
        
        'SELECIONA O VALOR DO ITEM NA NOTA
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) + _
                        ((VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) * _
                         (VFX_ITENS(XGI_INDICE, 11) / 100))
            XLF_PCITEM = XLF_VLITEM / XLF_VLNOTAIPI
            
            XLT_CONTAESTOQUE = ""
            XLT_CONTAAPLICACAO = ""
            XLB_TESTA = funChecaCategoria(VFX_ITENS(XGI_INDICE, 13), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
            If VLX_CONTCAT(0, 0) = Empty Then
                VLX_CONTCAT(0, 0) = XLT_CONTAESTOQUE
                'VLX_CONTCAT(0, 1) = XLT_CONTAAPLICACAO
                'VLX_CONTCAT(0, 2) = XLF_PCITEM
                VLX_CONTCAT(0, 1) = (CDbl(TxtVlFreteFob) * XLF_PCITEM)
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
                VLX_CONTCAT(XLI_CATEGORIA, 1) = VLX_CONTCAT(XLI_CATEGORIA, 1) + (CDbl(TxtVlFreteFob) * XLF_PCITEM)
            End If
        Next
        
        'Pegar a Conta do Fornecedor
        DatFornServico.Recordset.Bookmark = CboFornFob.SelectedItem
        XLT_CONTAFORNECEDOR = DatFornServico.Recordset.Fields("plco_cd_ContaCusto")
        XLT_DESCFORNECEDOR = DatFornServico.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'Origem = EF - Estoque Frete
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XFL_CODIGOENTRADA) & " AND " & _
                          "lanc_tx_Origem = 'EF' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        XLT_HISTORICO = "Frete (" & XLT_DESCFORNECEDOR & ") NF " & TxtNotaFob.Text
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        XLD_COMPETENCIA = DtpEntrega.Value
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EF' AND " & _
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
                            VLX_CONTCAT(XLI_X, 0) & "'," & _
                            "Null" & ", '" & _
                            XLT_CONTAFORNECEDOR & "', " & _
                            "Null" & ", " & _
                            FunTrataFloat(VLX_CONTCAT(XLI_X, 1)) & ", '" & _
                            FunTrataString(XLT_HISTORICO) & "', '" & _
                            "EF" & "'," & _
                            CStr(XFL_CODIGOENTRADA) & _
                            ")"
            Conexao.Execute XLT_SQL
        Next
        
    End If
    '***********************************************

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
    Dim XLO_CHECK           As ADODB.Recordset
    Dim XLT_SQL             As String
    Dim XLF_VLNOTA          As Double
    Dim XLF_VLNOTAIPI       As Double
    Dim XLF_VLITEM          As Double
    Dim XLF_PCITEM          As Double
    Dim XLT_PCR             As String
    Dim XLT_PCRCREDITO      As String
    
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
        'PEGA O VALOR TOTAL DA NOTA
        If ChkFrete.Value = 1 Then
            XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlFrete.Text) + _
                          CDbl(TxtVlSeguro.Text) + CDbl(TxtVlOutrasDespesas.Text) + _
                          CDbl(LblValIpi.Caption)) - CDbl(TxtVlDesconto.Text)
        Else
            XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlSeguro.Text) + _
                          CDbl(TxtVlOutrasDespesas.Text) + CDbl(LblValIpi.Caption)) - _
                          CDbl(TxtVlDesconto.Text)
        End If
        'SELECIONA VALOR TOTAL DA NOTA MAIS IPI
        XLF_VLNOTAIPI = CDbl(LblValMercadoria(0).Caption) + CDbl(LblValIpi.Caption)
        
        'SELECIONA O VALOR DO ITEM NA NOTA
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) + _
                        ((VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) * _
                         (VFX_ITENS(XGI_INDICE, 11) / 100))
            XLF_PCITEM = XLF_VLITEM / XLF_VLNOTAIPI
            
            XLT_CONTAESTOQUE = ""
            XLT_CONTAAPLICACAO = ""
            XLB_TESTA = funChecaCategoria(VFX_ITENS(XGI_INDICE, 13), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
            If VLX_CONTCAT(0, 0) = Empty Then
                'Foi tirado porque faturamento de consignação deve ser contabilizado como compra
                'Já que o consumo já foi contabilizado anteriormente
                'If XFB_APLICACAODIRETA Or XFT_ESTOQUEENTRADA = "7" Then
'Foi tirado porque a Aplicação Direta está contabilizando entrada e saída
'                If XFB_APLICACAODIRETA Then
'                    'Aplicação Direta ou Faturamento de Consignação
'                    VLX_CONTCAT(0, 0) = XLT_CONTAAPLICACAO
'                Else
                    'Compra ou Doação
                    VLX_CONTCAT(0, 0) = XLT_CONTAESTOQUE
'                End If
                'VLX_CONTCAT(0, 1) = XLT_CONTAAPLICACAO
                'VLX_CONTCAT(0, 2) = XLF_PCITEM
                VLX_CONTCAT(0, 1) = (XLF_VLNOTA * XLF_PCITEM)
            Else
                XLI_CATEGORIA = -1
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    'Foi tirado porque faturamento de consignação deve ser contabilizado como compra
                    'Já que o consumo já foi contabilizado anteriormente
                    'If XFB_APLICACAODIRETA Or XFT_ESTOQUEENTRADA = "7" Then
'Foi tirado porque a Aplicação Direta está contabilizando entrada e saída
'                    If XFB_APLICACAODIRETA Then
'                        If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) Then
'                            XLI_CATEGORIA = XLI_X
'                            Exit For
'                        End If
'                    Else
                        If XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 0) Then
                            XLI_CATEGORIA = XLI_X
                            Exit For
                        End If
'                    End If
                Next
                If XLI_CATEGORIA = -1 Then
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                    'Foi tirado porque faturamento de consignação deve ser contabilizado como compra
                    'Já que o consumo já foi contabilizado anteriormente
                    'If XFB_APLICACAODIRETA Or XFT_ESTOQUEENTRADA = "7" Then
'Foi tirado porque a Aplicação Direta está contabilizando entrada e saída
'                    If XFB_APLICACAODIRETA Then
'                        VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
'                    Else
                        VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAESTOQUE
'                    End If
                    VLX_CONTCAT(XLI_CATEGORIA, 1) = 0
                End If
                VLX_CONTCAT(XLI_CATEGORIA, 1) = VLX_CONTCAT(XLI_CATEGORIA, 1) + (XLF_VLNOTA * XLF_PCITEM)
            End If
        Next
        
        'Pegar a Conta do Fornecedor
        datFornecedor.Recordset.Bookmark = cboFornecedor(0).SelectedItem
        XLT_CONTAFORNECEDOR = datFornecedor.Recordset.Fields("plco_cd_ContaCusto") 'Qdo for doação, essa conta será substituida por receita de doacão (logo abaixo)
        XLT_DESCFORNECEDOR = datFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XFL_CODIGOENTRADA) & " AND " & _
                          "lanc_tx_Origem = 'EE' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
'A alteração não pode ser feita no financeiro pois iria contabilizar errado e o estoque não iria bater
'        '//////VERIFICAR QUANDO POSSUIR O LANÇAMENTO NO QUALICONT EXP. PELO QUALIFIN referente a esta NF////
'        If XGB_PQUALIFIN Then
'            XLT_SQL = "DELETE FROM Lancamentos " & _
'                        "WHERE lanc_cd_OrigemFin = " & XFL_NOTAFISCAL & " AND " & _
'                                "lanc_tx_Origem = 'FN' AND " & _
'                                "empr_cd_empresa = " & PCodEmpresa
'            Conexao.Execute XLT_SQL
'        End If
        
        XLT_PCR = "Null"
        XLT_PCRCREDITO = "Null"
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        If XFT_ESTOQUEENTRADA = "1" Then       'Compra
            XLT_HISTORICO = "Compra Mat. Estoque (" & XLT_DESCFORNECEDOR & ") NF " & TxtNNotaFiscal.Text
        ElseIf XFT_ESTOQUEENTRADA = "2" Then   'Doação
            XLT_HISTORICO = "Doação Mat. Estoque (" & XLT_DESCFORNECEDOR & ") NF " & TxtNNotaFiscal.Text
            'Qdo for Doação, a conta de crédito deverá ser a conta de receita definida nos padrões da empresa
            XLT_CONTAFORNECEDOR = XLT_CONTADOACAO
            
            DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
            XLT_PCRCREDITO = DatCrDestino.Recordset.Fields("cere_cd_pcr")
        ElseIf XFT_ESTOQUEENTRADA = "7" Then   'Fatura de Consignação
            XLT_HISTORICO = "Fat. de Consignação (" & XLT_DESCFORNECEDOR & ") NF " & TxtNNotaFiscal.Text
        End If
        
        If XFB_APLICACAODIRETA Then
            XLT_HISTORICO = "Aplicação Direta Mat(" & XLT_DESCFORNECEDOR & ") NF " & TxtNNotaFiscal.Text
'Não erxiste PCR na entrada, pois a aplicação direta está gerando dois registros
'            XLT_PCR = "'" & DatCrDestino.Recordset!cere_cd_PCR & "'"
        End If
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EE - Estoque Entrada
        XLD_COMPETENCIA = DtpEntrega.Value
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EE' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
            'XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            'XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        XLO_CHECK.Close
        Set XLO_CHECK = Nothing
        'Gravação dos Lançamentos
        'Não Grava na tabela de Lançamentos se o módulo de Contabilidade não estiver interligado
        If (PCliente <> "APAE") Then '07/12/09 As operações de Entrada e Saída de Material não serão registrdas na Contabilidade da Apae.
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
                                    XLT_CONTAFORNECEDOR & "', " & _
                                    XLT_PCRCREDITO & ", " & _
                                    FunTrataFloat(VLX_CONTCAT(XLI_X, 1)) & ", '" & _
                                    FunTrataString(XLT_HISTORICO) & "', '" & _
                                    "EE" & "'," & _
                                    CStr(XFL_CODIGOENTRADA) & _
                                    ")"
                    Conexao.Execute XLT_SQL
                Next
        End If
    End If
    '***********************************************

End Sub

Private Sub CboCrDestino_Change()
    If CboCrDestino.Text <> "" Then
        DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
        MskCrDestino.Mask = pPCRmascara
        MskCrDestino.Text = DatCrDestino.Recordset.Fields("cere_cd_estruturado").Value
    Else
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
    End If
End Sub
Private Sub CboFabricante_Change()
    If CboFabricante.Text <> "" Then
        DatFabricantes.Recordset.Bookmark = CboFabricante.SelectedItem
    End If
End Sub
Private Sub CboFornecedor_Change(Index As Integer)
    Dim XLO_CONSIGNACAO As ADODB.Recordset
    If cboFornecedor(Index).Text <> "" Then
        Select Case XFT_ESTOQUEENTRADA
        'compra
            Case 1
            'dados da nota
                datFornecedor.Recordset.Bookmark = cboFornecedor(Index).SelectedItem
                TabEntradaMateriais.TabEnabled(1) = True
                FraNotaFiscal.Enabled = True
                LblNNotaFiscal.Enabled = True
                TxtNNotaFiscal.Enabled = True
                LblSerie.Enabled = True
                TxtSerie.Enabled = True
                LblEntrega.Enabled = True
                DtpEntrega.Enabled = True
                LblEmissao.Enabled = True
                DtpEmissao.Enabled = True
                LblTipoDocumento.Enabled = True
                CboTipoDocumento.Enabled = True
                LblNatOperacao.Enabled = True
                mskNatOperacao.Enabled = True
                CboNaturezaOperacao.Enabled = True
                CmdLimpaNatOperacao.Enabled = True
            'aplicação direta
                PanCrDestino.Enabled = XFB_APLICACAODIRETA
                LblCrDestino.Enabled = XFB_APLICACAODIRETA
                MskCrDestino.Enabled = XFB_APLICACAODIRETA
                CboCrDestino.Enabled = XFB_APLICACAODIRETA
            'SITUAÇÃO
                LblNLoteFinanceiro.Enabled = True
                LblSituacao.Enabled = True
                OptNormal.Enabled = True
                OptPendente.Enabled = True
            'valores
                TabEntradaMateriais.TabEnabled(2) = True
                FraValoresNota.Enabled = True
                LblValMercadoria(0).Enabled = True
            'itens
                TabEntradaMateriais.TabEnabled(3) = True
                TDBGrid1.Enabled = True
                If ChkNAf.Value = 1 Then
                    CmdInserirItem.Enabled = False
                Else
                    CmdInserirItem.Enabled = True
                End If
                CmdAlterarItem.Enabled = True
                cmdExcluirItem.Enabled = True
            'tipo de entrada
                If IsNull(datFornecedor.Recordset.Fields("focl_vl_icms").Value) Then
                    TxtVlIcms.Text = FunFormtCasaDesc("0", 2)
                Else
                    TxtVlIcms.Text = datFornecedor.Recordset.Fields("focl_vl_icms").Value
                    TxtVlIcms.Text = FunFormtCasaDesc(TxtVlIcms.Text, 2)
                End If
                If ChkNAf.Value = 1 Then
                    If XInserir = "I" Then
                        LstAF.Clear
                        LstAfSelecionadas.Clear
                    End If
                    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
                    VFX_ITENS.Clear
                    TDBGrid1.Array = VFX_ITENS
                    TDBGrid1.ReBind
                    subAlimentaListaAF datFornecedor.Recordset.Fields("focl_cd_FornCli").Value
                Else
                    If XInserir = "I" Then
                        LstAF.Clear
                        LstAfSelecionadas.Clear
                    End If
                End If
                subHabValores True
            'CONDIÇÕES DE PAGAMENTO
                'TabEntradaMateriais.TabEnabled(4) = True
                TDBGrid2.Enabled = True
                CmdInserirCondPag.Enabled = True
                CmdAlterarCondPag.Enabled = True
                CmdExcluirCondPag.Enabled = True
                CmdGravar.Enabled = True

'doação, REMESSA de consignação
            Case 2, 3
            'dados da nota
                cboFornecedor(0).BoundText = cboFornecedor(1).BoundText
                If Not IsNull(cboFornecedor(1).SelectedItem) Then
                    datFornecedor.Recordset.Bookmark = cboFornecedor(1).SelectedItem
                End If
                FraNotaFiscal.Enabled = True
                LblNNotaFiscal.Enabled = True
                TxtNNotaFiscal.Enabled = True
                LblSerie.Enabled = True
                TxtSerie.Enabled = True
                LblEntrega.Enabled = True
                DtpEntrega.Enabled = True
                LblEmissao.Enabled = True
                DtpEmissao.Enabled = True
                LblTipoDocumento.Enabled = True
                If XFT_ESTOQUEENTRADA = "3" Then
                    CboTipoDocumento.Enabled = False
                Else
                    CboTipoDocumento.Enabled = True
                End If
                LblNatOperacao.Enabled = True
                mskNatOperacao.Enabled = True
                CboNaturezaOperacao.Enabled = True
                CmdLimpaNatOperacao.Enabled = True
            'aplicação direta
                If XFT_ESTOQUEENTRADA = 2 Then ' Doação
                    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & _
                                PCodEmpresa & " and cere_tx_tipo = 'A' and cere_tx_status = 'A' ORDER BY cere_tx_Descricao"
                    subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
                    
                    PanCrDestino.Enabled = True
                    LblCrDestino.Enabled = True
                    MskCrDestino.Enabled = True
                    CboCrDestino.Enabled = True
                Else
                    PanCrDestino.Enabled = XFB_APLICACAODIRETA
                    LblCrDestino.Enabled = XFB_APLICACAODIRETA
                    MskCrDestino.Enabled = XFB_APLICACAODIRETA
                    CboCrDestino.Enabled = XFB_APLICACAODIRETA
                End If
                LblNLoteFinanceiro.Enabled = True
            'itens
                TabEntradaMateriais.TabEnabled(3) = True
                TDBGrid1.Enabled = True
                CmdInserirItem.Enabled = True
                CmdAlterarItem.Enabled = True
                cmdExcluirItem.Enabled = True
                CmdGravar.Enabled = True

'fatura de consignação
            Case 7
            'dados da nota
                cboFornecedor(0).BoundText = cboFornecedor(1).BoundText
                If Not IsNull(cboFornecedor(1).SelectedItem) Then
                    datFornecedor.Recordset.Bookmark = cboFornecedor(1).SelectedItem
                End If
                TabEntradaMateriais.TabEnabled(1) = True
                FraNotaFiscal.Enabled = True
                LblNNotaFiscal.Enabled = True
                TxtNNotaFiscal.Enabled = True
                LblSerie.Enabled = True
                TxtSerie.Enabled = True
                LblEntrega.Enabled = True
                DtpEntrega.Enabled = True
                LblEmissao.Enabled = True
                DtpEmissao.Enabled = True
                LblTipoDocumento.Enabled = False
                CboTipoDocumento.Enabled = False
                LblNatOperacao.Enabled = True
                mskNatOperacao.Enabled = True
                CboNaturezaOperacao.Enabled = True
                CmdLimpaNatOperacao.Enabled = True
            'SITUAÇÃO
                LblNLoteFinanceiro.Enabled = True
                LblSituacao.Enabled = True
                OptNormal.Enabled = True
                OptPendente.Enabled = True
            'valores
                TabEntradaMateriais.TabEnabled(2) = True
                FraValoresNota.Enabled = True
                LblValMercadoria(0).Enabled = True
            'itens
                TabEntradaMateriais.TabEnabled(3) = True
                TDBGrid1.Enabled = True
                CmdInserirItem.Enabled = False
                CmdAlterarItem.Enabled = True
                cmdExcluirItem.Enabled = True
            'CONDIÇÕES DE PAGAMENTO
                TabEntradaMateriais.TabEnabled(4) = True
                TDBGrid2.Enabled = True
                CmdInserirCondPag.Enabled = True
                CmdAlterarCondPag.Enabled = True
                CmdExcluirCondPag.Enabled = True
                CmdGravar.Enabled = True
            'PRENCHE ITENS DE FATURA DE CONSIGNAÇÃO
                If XInserir = "I" Then
                    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
                    VFX_ITENS.Clear
                    Set TDBGrid1.Array = VFX_ITENS
                    TDBGrid1.ReBind
                    
                    XGT_SQL = "SELECT * FROM ConsEstFaturaConsignacao WHERE focl_cd_FornCli=" & _
                    datFornecedor.Recordset.Fields("focl_cd_FornCli")
                    SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico
                    Do While Not XLO_CONSIGNACAO.EOF
                        If XLO_CONSIGNACAO.Fields("Quantidade") > 0 Then
                            If VFX_ITENS(0, 0) = Empty Then
                                XGI_INDICE = 0
                            Else
                                VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                                XGI_INDICE = VFX_ITENS.UpperBound(1)
                            End If
                            
                            VFX_ITENS(XGI_INDICE, 0) = Format(XLO_CONSIGNACAO.Fields("mate_cd_reduzido").Value, "00000") & "-" & _
                                                              XLO_CONSIGNACAO.Fields("mate_nr_Digito").Value
                            VFX_ITENS(XGI_INDICE, 1) = XLO_CONSIGNACAO.Fields("mate_tx_NomeGenerico").Value
                            VFX_ITENS(XGI_INDICE, 2) = FunNulo(XLO_CONSIGNACAO.Fields("fabr_tx_Fabricante").Value)
                            VFX_ITENS(XGI_INDICE, 3) = funUnPadrao(XLO_CONSIGNACAO.Fields("mate_cd_Reduzido"))
                            VFX_ITENS(XGI_INDICE, 4) = XLO_CONSIGNACAO.Fields("Quantidade").Value
                            VFX_ITENS(XGI_INDICE, 5) = XLO_CONSIGNACAO.Fields("cons_vl_VlEntrada").Value
                            VFX_ITENS(XGI_INDICE, 6) = (XLO_CONSIGNACAO.Fields("cons_vl_VlEntrada").Value * XLO_CONSIGNACAO.Fields("iten_vl_PercIPI").Value) / 100
                            VFX_ITENS(XGI_INDICE, 7) = XLO_CONSIGNACAO.Fields("fabr_cd_Codigo").Value
                            VFX_ITENS(XGI_INDICE, 8) = XLO_CONSIGNACAO.Fields("mate_cd_Estoque").Value
                            VFX_ITENS(XGI_INDICE, 9) = XLO_CONSIGNACAO.Fields("mate_cd_reduzido").Value
                            VFX_ITENS(XGI_INDICE, 10) = ""
                            VFX_ITENS(XGI_INDICE, 11) = XLO_CONSIGNACAO.Fields("iten_vl_PercIPI").Value
                            VFX_ITENS(XGI_INDICE, 12) = ""
                            VFX_ITENS(XGI_INDICE, 13) = XLO_CONSIGNACAO.Fields("cate_cd_Categoria").Value
                            VFX_ITENS(XGI_INDICE, 14) = XLO_CONSIGNACAO.Fields("iten_cd_NaturezaItem").Value
                            VFX_ITENS(XGI_INDICE, 15) = XLO_CONSIGNACAO.Fields("cons_nr_Ordem").Value
                            VFX_ITENS(XGI_INDICE, 16) = XLO_CONSIGNACAO.Fields("Quantidade").Value
                            VFX_ITENS(XGI_INDICE, 17) = funUnPadrao(XLO_CONSIGNACAO.Fields("mate_cd_Reduzido"))
                            VFX_ITENS(XGI_INDICE, 18) = XLO_CONSIGNACAO.Fields("enma_nr_Ordem").Value
                            VFX_ITENS(XGI_INDICE, 19) = XLO_CONSIGNACAO.Fields("enma_nr_NotaFiscal").Value
                        End If
                        XLO_CONSIGNACAO.MoveNext
                    Loop
                    TDBGrid1.ReBind
                    XLO_CONSIGNACAO.Close
                    Set XLO_CONSIGNACAO = Nothing
                    subAtualizaTotalItem
                End If
        End Select
    Else
        SubDesabilitaCampos
    End If
End Sub
Private Sub CboFornFob_Change()
    If CboFornFob.Text <> "" Then
        DatFornServico.Recordset.Bookmark = CboFornFob.SelectedItem
        If IsNull(DatFornServico.Recordset.Fields("focl_vl_icms").Value) Then
            TxtPercIcmsFob.Text = 0
        Else
            TxtPercIcmsFob.Text = DatFornServico.Recordset.Fields("focl_vl_icms").Value
        End If
    End If
End Sub
Private Sub CboMaterial_Change()
    Dim XLO_CUSTOMEDIO  As ADODB.Recordset
    Dim XLF_FATOR       As Double
    Dim XLT_MATERIAL    As String
    Dim XLT_SQL         As String
    
    
        
    If CboMaterial.Text <> "" Then
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
                
        'Categoria
        DatCategoria.Recordset.MoveFirst
        DatCategoria.Recordset.Find "cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        Call SubAjustaPainelCategoria(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), DatCategoria.Recordset.Fields("cate_cd_UltNivel"))
        
        If PCliente <> "APAE" Then '09/12/09 - Para o cliente Apae não será necessária a Conta Aplicação já que não haverá registro na tabela Lancamentos.
            If FunVerificaCategoria = False Then
                MsgBox "Favor cadastrar a conta contábil da categoria do material!", vbInformation, "Conta Contábil da Categoria"
                CboMaterial.Text = ""
                mskCodMaterial.PromptInclude = False
                mskCodMaterial.Text = ""
                mskCodMaterial.PromptInclude = True
                If (mskCodMaterial.Enabled = True And mskCodMaterial.Visible = True) Then
                    mskCodMaterial.SetFocus
                End If
                Exit Sub
            End If
        End If
        
        DatCategoria.Recordset.MoveFirst
        DatCategoria.Recordset.Find "cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        Call SubAjustaPainelCategoria(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), DatCategoria.Recordset.Fields("cate_cd_UltNivel"))
        
        
        
        'unidade padrão de fornecimento
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDadosNV DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadeFornecimento='S'"
        CboUnidadeFornecimento.BoundText = ""
        XFT_UNIITEM = ""
        
        If Not DatUnidadeFornecimento.Recordset.EOF Then
            CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
        End If
        
        'informações do material a depender da operação executada
        Select Case XFT_ESTOQUEENTRADA
            Case 1  'compra
                'valor do ipi do material
                If XFT_ITENSMATERIAIS = "I" Then
                    XFF_IPI = DatMateriais.Recordset.Fields("mate_nr_PercIPI").Value
                Else
                    XFF_IPI = VFX_ITENS(TDBGrid1.Bookmark, 11)
                End If
                LblVlIpiItem.Enabled = True
                LblVlIpiItem.Visible = True
                TxtVlIpiItem.Enabled = True
                TxtVlIpiItem.Visible = True
                lblPercIPI.Enabled = True
                lblPercIPI.Visible = True
                TxtPercIPIitem.Enabled = True
                TxtPercIPIitem.Visible = True
                TxtVlUnitarioItem.Enabled = True
            Case 2  'doação
                'valor do ipi
                XFF_IPI = 0
                XLT_MATERIAL = DatMateriais.Recordset.Fields("mate_cd_reduzido")
                
                XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(Me.DtpEmissao.Value, NomeSgbd) & ", " & XLT_MATERIAL & ", " & CStr(PCodEmpresa)
                SubQOpenRecordset XLO_CUSTOMEDIO, XLT_SQL, Estatico
                
                If Not XLO_CUSTOMEDIO.EOF Then

                    If CDbl(XLO_CUSTOMEDIO!CustoMedio) <> 0 Then
                    
                    
                        If DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento = funUnPadrao(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value) Then
                            TxtVlUnitarioItem.Text = CDbl(XLO_CUSTOMEDIO!CustoMedio)
                        Else
                            XLF_FATOR = 1 / FunConverteUnContrPadrao(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento, 1)
                            TxtVlUnitarioItem.Text = CDbl(XLO_CUSTOMEDIO!CustoMedio) / XLF_FATOR
                        End If
                        TxtVlUnitarioItem.Enabled = False
                             
                    ElseIf CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) = 0 Then
                        MsgBox "Não há saldo desse material na data solicitada. Informe o valor do custo médio do material manualmente", vbInformation, "ATENÇÃO"
                                        
                        TxtVlUnitarioItem.Text = ""
                        TxtVlUnitarioItem.Enabled = True
                        TxtVlUnitarioItem.SetFocus
                    ElseIf CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) > 0 Then
                        MsgBox "Ocorreu um erro com o cálculo do custo médio do material " & mskCodMaterial.Text & ". Entre em contato com o suporte. Essa operação foi cancelada. Se você estava inserindo uma doação do material " & mskCodMaterial.Text & " em conjunto com outros materiais, não insira o material " & mskCodMaterial.Text & " na doação e você poderá continuar a operação", vbCritical, "ATENÇÃO"
                        XLO_CUSTOMEDIO.Close
                        Set XLO_CUSTOMEDIO = Nothing
                        Exit Sub
                    End If
                Else
                        MsgBox "Não há saldo desse material na data solicitada. Informe o valor do custo médio do material manualmente", vbInformation, "ATENÇÃO"
                        TxtVlUnitarioItem.Text = ""
                        TxtVlUnitarioItem.Enabled = True
                        TxtVlUnitarioItem.SetFocus
                End If
                XLO_CUSTOMEDIO.Close
                Set XLO_CUSTOMEDIO = Nothing
                
                
                
                'verifica se ja foi cadastrado algum item com este material
                If TxtVlUnitarioItem.Enabled Then
                    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                        If FunNuloVal(VFX_ITENS(XGI_INDICE, 9)) = FunNuloVal(DatMateriais.Recordset.Fields("mate_cd_reduzido")) Then
                            TxtVlUnitarioItem.Text = FunFormtCasaDesc(FunNuloVal(VFX_ITENS(XGI_INDICE, 5)), 0)
                            TxtVlUnitarioItem.Enabled = False
                            Exit For
                        End If
                    Next
                End If
            Case 3
                TxtVlUnitarioItem.Enabled = True
        End Select
        
        'liberação de campos comuns
        LblFabricante.Enabled = True
        If CboFabricante.Visible Then
            CboFabricante.Enabled = True
        End If
        cmdLimpaFabricante.Enabled = True
        LblUnidadeFornecimentoItem.Enabled = True
        CboUnidadeFornecimento.Enabled = True
        LblVlUnitarioItem.Enabled = True
        LblQuantidadeItem.Enabled = True
        TxtVlQuantidadeItem.Enabled = True
        CmdConfirmarItem.Enabled = True
    Else
        Call SubAjustaPainelCategoria("", pCategoriaNivel)
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        LblFabricante.Enabled = False
        CboFabricante.BoundText = ""
        CboFabricante.Enabled = False
        cmdLimpaFabricante.Enabled = False
        LblUnidadeFornecimentoItem.Enabled = False
        CboUnidadeFornecimento.BoundText = ""
        CboUnidadeFornecimento.Enabled = False
        LblVlUnitarioItem.Enabled = False
        TxtVlUnitarioItem.Text = FunFormtCasaDesc("0", 0)
        TxtVlUnitarioItem.Enabled = False
        LblQuantidadeItem.Enabled = False
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc("0", 0)
        TxtVlQuantidadeItem.Enabled = False
        LblVlIpiItem.Enabled = False
        TxtVlIpiItem.Text = FunFormtCasaDesc("0", 0)
        TxtVlIpiItem.Enabled = False
        CmdConfirmarItem.Enabled = False
    End If
End Sub

Private Sub CboMaterial_DblClick(Area As Integer)
 
    FrmMateriais.Show 1
    Set Formulario = FrmMateriais
    Formulario.Top = 1000
    Formulario.Left = 0
    
    Me.DatMateriais.Refresh
    Me.CboMaterial.BoundText = XGV_MATERIAIS
    
End Sub

Private Sub CboNaturezaOperacao_Change()
    mskNatOperacao.PromptInclude = False
    If CboNaturezaOperacao.Text <> "" Then
        DatNaturezaOperacao.Recordset.Bookmark = CboNaturezaOperacao.SelectedItem
        mskNatOperacao.Text = DatNaturezaOperacao.Recordset.Fields("naop_cd_CodigoReceita")
    Else
        mskNatOperacao.Text = "   "
    End If
    mskNatOperacao.PromptInclude = True
End Sub
Private Sub CboTipoDocFob_Change()
    If CboTipoDocFob.Text <> "" Then
        DatTipDocFob.Recordset.Bookmark = CboTipoDocFob.SelectedItem
    End If
End Sub
Private Sub CboTipoDocFob_GotFocus()
    If TabEntradaMateriais.TabEnabled(5) Then
        TabEntradaMateriais.Tab = 5
    End If
End Sub
Private Sub CboTipoDocumento_Change()
    If CboTipoDocumento.Text <> "" Then
        DatTipoDocumento.Recordset.Bookmark = CboTipoDocumento.SelectedItem
        If DatTipoDocumento.Recordset.Fields("tido_tx_duplicata") = 1 Then
            CmdInserirCondPag.Enabled = False
            CmdExcluirCondPag.Enabled = False
        End If
    End If
End Sub
Private Sub CboUnidadeFornecimento_Change()
    Dim XLF_QTATUAL As Double
    Dim XLF_QTNOVA  As Double
    Dim XLF_FATOR   As Double
    'CONVERTE UNIDADE
    If FunNulo(CboUnidadeFornecimento.Text) <> "" Then
        If CboUnidadeFornecimento.Text <> XFT_UNIITEM Then
            XLF_QTATUAL = TxtVlQuantidadeItem.Text
            If XLF_QTATUAL <> 0 Then
                If XFT_ESTOQUEENTRADA = "1" Then
                    XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                                               FunNuloVal(TxtVlQuantidadeItem.Text), _
                                               XFT_UNIITEM, CboUnidadeFornecimento.Text)
                Else
                    XLF_QTNOVA = FunConverteUnContr(CboMaterial.BoundText, _
                                               FunNuloVal(TxtVlQuantidadeItem.Text), _
                                               XFT_UNIITEM, CboUnidadeFornecimento.Text)
                End If
                TxtVlQuantidadeItem.Text = CDbl(XLF_QTNOVA)
                TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TxtVlQuantidadeItem.Text, 0)
                XLF_FATOR = XLF_QTNOVA / XLF_QTATUAL
            Else
                If FunNulo(XFT_UNIITEM) = "" Then
                    XFT_UNIITEM = CboUnidadeFornecimento.Text
                End If
                If XFT_ESTOQUEENTRADA = "1" Then
                    XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                                               "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                Else
                    If CboMaterial.BoundText <> "" Then
                        XLF_QTNOVA = FunConverteUnContr(CboMaterial.BoundText, _
                                                   "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                    End If
                End If
                If XLF_QTNOVA > 0 Then
                    XLF_FATOR = XLF_QTNOVA / 1
                Else
                    XLF_FATOR = 1
                End If
            End If
            TxtVlUnitarioItem.Text = TxtVlUnitarioItem.Text / XLF_FATOR
            TxtVlUnitarioItem.Text = FunFormtCasaDesc(TxtVlUnitarioItem.Text, 0)
            TxtVlIpiItem.Text = CDbl(Trim(TxtVlUnitarioItem.Text)) * _
                                CDbl(Trim(TxtVlQuantidadeItem.Text)) * _
                                 XFF_IPI / 100
            TxtVlIpiItem.Text = FunFormtCasaDesc(TxtVlIpiItem.Text, 2)
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub
Private Sub chkFrete_Click()
    Dim XLT_SQL As String
    If ChkFrete.Value = 1 Then
        TabEntradaMateriais.TabEnabled(5) = False
        FraFreteFob.Enabled = False
        FraIcmsFob.Enabled = False
        FraCondPagFob.Enabled = False
        If FraValoresNota.Enabled Then
            TxtVlFrete.Enabled = True
        Else
            TxtVlFrete.Enabled = False
        End If
    Else
        'Tipo de Documentos Fob
        XGT_SQL = "SELECT * FROM TipoDocumentos WHERE tido_tx_Estoque='1' " & _
            " ORDER BY tido_tx_Descricao"
        subConectarControleDadosNV DatTipDocFob, XGT_SQL, Estatico

        'Fornecedores de Serviços
        XLT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                  "WHERE ((focl_tx_Classe = 'F' AND " & _
                  "      focl_tx_Tipo = 'J') OR " & _
                  "      focl_cd_forncli = " & CStr(datFornecedor.Recordset!focl_cd_FornCli) & ") AND " & _
                        "empr_cd_Empresa = " & CStr(PCodEmpresa)
        'XLT_SQL = "SELECT * FROM FornClientes WHERE (focl_tx_Classe='F' AND focl_tx_Tipo='J')" & _
                  " OR focl_cd_forncli=" & DatFornecedor.Recordset!focl_cd_forncli
        subConectarControleDadosNV DatFornServico, XLT_SQL, Estatico
        CboFornFob.ListField = "focl_tx_Fantasia"
        CboFornFob.BoundColumn = "focl_cd_FornCli"
        VFX_CONDPAGFOB.ReDim 0, 0, 0, TDBGrid3.Columns.Count
        VFX_CONDPAGFOB.Clear
        TDBGrid3.Array = VFX_CONDPAGFOB
        TabEntradaMateriais.TabEnabled(5) = True
        CboTipoDocFob.Text = "NOTA FISCAL CONHECIMENTO FRETE"
        FraFreteFob.Enabled = True
        FraIcmsFob.Enabled = True
        FraCondPagFob.Enabled = True
        DtpEmissaoFob.Value = DtpEntrega.Value
        TxtNotaFob.Text = ""
        TxtSerieFob.Text = ""
        TxtVlFreteFob.Text = FunFormtCasaDesc("0", 0)
        TxtVlBaseIcmsFob.Text = FunFormtCasaDesc("0", 2)
        TxtPercIcmsFob.Text = FunFormtCasaDesc("0", 0)
        TxtVlFrete.Text = FunFormtCasaDesc("0", 0)
        TxtVlFrete.Enabled = False
    End If
    subAtualizaTotal
End Sub
Private Sub ChkNAf_Click()
    If ChkNAf.Value = 0 Then
        TxtNumAf.Text = ""
        TxtNumAf.Enabled = False
        LstAF.Clear
        LstAfSelecionadas.Clear
        If XFT_ESTOQUEENTRADA <> "7" Then
            XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                      "WHERE focl_tx_Classe = 'F' AND " & _
                      "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                            "empr_cd_Empresa = " & CStr(PCodEmpresa) & _
                      " ORDER BY focl_tx_fantasia"
        Else
            XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                      "WHERE focl_tx_Classe = 'F' AND " & _
                      "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                      "      empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                            "focl_cd_FornCli in " & _
                                 "(SELECT DISTINCT focl_cd_FornCli FROM Consignacoes "
            If XInserir = "I" Then
                XGT_SQL = XGT_SQL & "WHERE cons_vl_QuantFaturado < cons_vl_QuantEntrada)"
            Else
                XGT_SQL = XGT_SQL & ")"
            End If
            XGT_SQL = XGT_SQL & " ORDER BY focl_tx_fantasia"
        End If
    Else
        If XFT_ESTOQUEENTRADA <> "7" Then
            If XInserir = "I" Then
                'Só mostra os fornecedores que possui autorização de fornecimento em aberto
                XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                          "WHERE focl_tx_Classe = 'F' AND " & _
                          "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                                "empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND " & _
                                "focl_cd_FornCli IN " & _
                                    "(SELECT DISTINCt focl_cd_FornCli FROM " & _
                                        "AutorizacoesFornecimentos WHERE aufo_dt_Fechamento is null) " & _
                          "ORDER BY focl_tx_fantasia"
            Else
                XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                          "WHERE focl_tx_Classe = 'F' AND " & _
                          "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                                "empr_cd_Empresa = " & CStr(PCodEmpresa) & _
                          "ORDER BY focl_tx_fantasia"

            End If
        Else
            XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                      "WHERE focl_tx_Classe = 'F' AND " & _
                      "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                            "empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND " & _
                            "focl_cd_FornCli in " & _
                                "(SELECT DISTINCT focl_cd_FornCli FROM Consignacoes "
            If XInserir = "I" Then
                XGT_SQL = XGT_SQL & "WHERE cons_vl_QuantFaturado < cons_vl_QuantEntrada)"
            Else
                XGT_SQL = XGT_SQL & ")"
            End If
            XGT_SQL = XGT_SQL & " ORDER BY focl_tx_fantasia"
        End If
        TxtNumAf.Text = ""
        TxtNumAf.Enabled = True
    End If
    subConectarControleDadosNV datFornecedor, XGT_SQL, Estatico
    cboFornecedor(0).BoundText = ""
    cboFornecedor(1).BoundText = ""
End Sub
Private Sub ChkNAf_GotFocus()
    TabEntradaMateriais.Tab = 0
End Sub
Private Sub ChkUnica_Click()
    If ChkUnica.Value = 1 Then
        LblNParcela.Caption = "U"
        TxtVlParcela.Text = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 0)
        LblVlParcela.Enabled = False
        TxtVlParcela.Enabled = False
    Else
        If VFX_CONDPAGAMENTO(0, 0) = Empty Then
            LblNParcela.Caption = "A"
            XFF_VLCODPAG = CDbl(LblVlTotalNotaFiscal.Caption)
        Else
            If VFX_CONDPAGAMENTO.UpperBound(1) = 0 Then
                If VFX_CONDPAGAMENTO(0, 0) <> "U" Then
                    LblNParcela.Caption = "B"
                Else
                    LblNParcela.Caption = "A"
                    XFF_VLCODPAG = CDbl(LblVlTotalNotaFiscal.Caption)
                End If
            Else
                LblNParcela.Caption = Chr(VFX_CONDPAGAMENTO.UpperBound(1) + 66)
            End If
        End If
        LblVlParcela.Enabled = True
        TxtVlParcela.Text = XFF_VLCODPAG
        TxtVlParcela.Text = FunFormtCasaDesc(TxtVlParcela.Text, 0)
        TxtVlParcela.Enabled = True
    End If
End Sub
Private Sub ChkUnicaFob_Click()
    If ChkUnicaFob.Value = 1 Then
        LblNumParcelaFob.Caption = "U"
        TxtVlParcFob.Text = LblVlTotPagFob.Caption
        LblVlParcFob.Enabled = False
        TxtVlParcFob.Enabled = False
    Else
        If VFX_CONDPAGFOB(0, 0) = Empty Then
            LblNumParcelaFob.Caption = "A"
            XFF_VLCODPAGFOB = CDbl(LblVlTotPagFob.Caption)
        Else
            If VFX_CONDPAGFOB.UpperBound(1) = 0 Then
                If VFX_CONDPAGFOB(0, 0) <> "U" Then
                    LblNumParcelaFob.Caption = "B"
                Else
                    LblNumParcelaFob.Caption = "A"
                    XFF_VLCODPAGFOB = CDbl(LblVlTotPagFob.Caption)
                End If
            Else
                LblNumParcelaFob.Caption = Chr(VFX_CONDPAGFOB.UpperBound(1) + 66)
            End If
        End If
        LblVlParcFob.Enabled = True
        TxtVlParcFob.Enabled = True
        TxtVlParcFob.Text = XFF_VLCODPAGFOB
    End If
End Sub
Private Sub CmdAlterarCondPagFob_Click()
    If VFX_CONDPAGFOB(0, 0) <> Empty Then
        If FunNulo(LblNFiscalFobFin) <> "" Then
            If FunDescAcres(TDBGrid3.Columns("Duplicata")) Then Exit Sub
            If FunDuplRealizada(TDBGrid3.Columns("Duplicata")) Then Exit Sub
        End If
        XFT_CONDPAGFOB = "A"
        PanCondPagFob.Tag = TDBGrid3.Columns("Cód.").Text
        TDBGrid3.Enabled = False
        PanCondPagFob.Visible = True
        PanCondPagFob.Enabled = True
        LblVlTotPagFob.Caption = FunFormtCasaDesc(TxtVlFreteFob.Text, 2)
        If TDBGrid3.Columns("Unica").Text = "U" Then
            ChkUnicaFob.Value = 1
        Else
            ChkUnicaFob.Value = 0
        End If
        LblNumParcelaFob.Caption = TDBGrid3.Columns("Cód.").Text
        DtpDtVencFob.Value = TDBGrid3.Columns("Data Vencimento").Text
        TxtVlParcFob.Text = FunFormtCasaDesc(TDBGrid3.Columns("Valor da Parcela").Text, 0)
        TabEntradaMateriais.Enabled = False
        CmdGravar.Enabled = False
        CmdDesistir.Enabled = False
        ChkUnicaFob.SetFocus
    End If
End Sub
Private Sub CmdAlterarCondPag_Click()
    If VFX_CONDPAGAMENTO(0, 0) <> Empty Then
        'VERIFICA SE DUPLICATA ESTA NO FINANCEIRO, CASE ESTEJA, VERIFICA SE EXISTE DESCONTOACRECIMO
        If FunNulo(lblNotaFiscalFin) <> "" Then
            If FunDescAcres(TDBGrid2.Columns("Duplicata")) Then Exit Sub
            If FunDuplRealizada(TDBGrid2.Columns("Duplicata")) Then Exit Sub
        End If
        XFT_CONDPAGAMENTO = "A"
        PanCadCondPag.Tag = TDBGrid2.Columns("Cód.").Text
        TDBGrid2.Enabled = False
        PanCadCondPag.Visible = True
        PanCadCondPag.Enabled = True
        LblVlTotNotaCondPag.Caption = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 0)
        If TDBGrid2.Columns("Unica").Text = "U" Then
            ChkUnica.Value = 1
        Else
            ChkUnica.Value = 0
        End If
        LblNParcela.Caption = TDBGrid2.Columns("Cód.").Text
        DtpDtVencimento.Value = TDBGrid2.Columns("Data Vencimento").Text
        TxtVlParcela.Text = FunFormtCasaDesc(TDBGrid2.Columns("Valor da Parcela").Text, 0)
        If DatTipoDocumento.Recordset.Fields("tido_tx_duplicata") = 1 Then
            ChkUnica.Enabled = False
        End If
        TabEntradaMateriais.Enabled = False
        CmdGravar.Enabled = False
        CmdDesistir.Enabled = False
        If ChkUnica.Enabled Then
'            ChkUnica.SetFocus
        End If
    End If
End Sub
Private Sub CmdAlterarItem_Click()
    Dim XLO_CONSIGNACAO As ADODB.Recordset
    
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    If XFT_ESTOQUEENTRADA = 3 And XFL_CODIGOENTRADA <> -1 Then
        XGT_SQL = "SELECT * FROM Consignacoes WHERE enma_nr_Ordem=" & XFL_CODIGOENTRADA & _
        " AND iten_cd_Codigo=" & TDBGrid1.Columns("CodItem")
        SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico
        If Not XLO_CONSIGNACAO.EOF Then
            If XLO_CONSIGNACAO.Fields("cons_vl_QuantFaturado").Value <> 0 Then
                MsgBox "Não é possível alterar os dados do Item, pois já existe fatura", vbCritical + vbOKOnly + vbApplicationModal, "ATENÇÃO"
                XLO_CONSIGNACAO.Close
                Exit Sub
            End If
        End If
        XLO_CONSIGNACAO.Close
    End If
    XFT_ITENSMATERIAIS = "A"
    TDBGrid1.Enabled = False
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    PanCadItem.Tag = TDBGrid1.Bookmark
    TxtVlUnitarioItem.Text = 0
    TxtVlQuantidadeItem.Text = 0
    TxtVlIpiItem.Text = 0
    CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
    CboMaterial_Change
    If XFT_ESTOQUEENTRADA = 1 Then
        CboFabricante.BoundText = TDBGrid1.Columns("CodFabricante").Value
    Else
        LblFabricante.Enabled = False
        LblFabricante.Visible = False
        cmdLimpaFabricante.Enabled = False
        cmdLimpaFabricante.Visible = False
        CboFabricante.Enabled = False
        CboFabricante.Visible = False
    End If
    TxtVlUnitarioItem.Text = FunFormtCasaDesc(TDBGrid1.Columns("Vl Unit.").Text, 0)
    TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TDBGrid1.Columns("Qtd.").Text, 0)
    TxtVlIpiItem.Text = FunFormtCasaDesc(TDBGrid1.Columns("Vl Ipi").Text, 2)
    XFT_UNIITEM = TDBGrid1.Columns("Un. Forn").Value
    CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
    If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 7 Then
        LblVlIpiItem.Enabled = True
        TxtVlIpiItem.Enabled = True
    Else
        LblVlIpiItem.Enabled = False
        LblVlIpiItem.Visible = False
        TxtVlIpiItem.Enabled = False
        TxtVlIpiItem.Visible = False
    End If
    If XFT_ESTOQUEENTRADA = 7 Then
        LblUnidadeFornecimentoItem.Enabled = False
        CboUnidadeFornecimento.Enabled = False
        
    End If
    TabEntradaMateriais.Enabled = False
    PanCategoria.Enabled = False
    LblCodMaterial.Enabled = False
    mskCodMaterial.Enabled = False
    CboMaterial.Enabled = False
    For XGI_INDICE = 0 To pCategoriaNivel
        LblNivel(XGI_INDICE).Enabled = False
    Next
    CmdGravar.Enabled = False
    CmdDesistir.Enabled = False
    If CboFabricante.Visible And CboFabricante.Enabled = True Then
        CboFabricante.SetFocus
    End If
End Sub
Private Sub CmdConfirmaCondPag_Click()
    Dim XLT_Unica As String
    Dim XLF_VLPARCELAS As Double
    'verificações
    If DtpDtVencimento.Value < DtpEmissao.Value Then
        MsgBox "Data de Vencimento Anterior a Data de Emissão", vbCritical + vbOKOnly, "ATENÇÃO"
        DtpDtVencimento.Value = DtpEmissao.Value
        DtpDtVencimento.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlParcela.Text) Then
        MsgBox "Valor da Parcela tem de ser Numerico", vbCritical + vbOKOnly, "ATENÇÃO"
        TxtVlParcela.Text = 0
        TxtVlParcela.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlParcela.Text) > CDbl(LblVlTotNotaCondPag.Caption) Then
        MsgBox "Valor da Parcela não pode ser maior que o valor da NF.", vbCritical + vbOKOnly, "ATENÇÃO"
        If TxtVlParcela.Enabled = True Then TxtVlParcela.SetFocus
        Exit Sub
    End If
    'checa para ver se total de parcelar é superior a total da nota
    If CDbl(TxtVlParcela.Text) = CDbl(LblVlTotNotaCondPag.Caption) Then
        ChkUnica.Value = 1
    Else
        ChkUnica.Value = 0
    End If
    
    If ChkUnica = 1 Then
        If XFT_CONDPAGAMENTO = "I" Then
            TDBGrid2.MoveFirst
            VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
            VFX_CONDPAGAMENTO.Clear
            TDBGrid2.Array = VFX_CONDPAGAMENTO
            TDBGrid2.ReBind
        End If
    Else
        XGI_INDICE = 0
        If VFX_CONDPAGAMENTO(XGI_INDICE, 4) <> "U" Then
            For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                If VFX_CONDPAGAMENTO(XGI_INDICE, 0) <> PanCadCondPag.Tag Then
                    XLF_VLPARCELAS = XLF_VLPARCELAS + VFX_CONDPAGAMENTO(XGI_INDICE, 3)
                End If
            Next
            XLF_VLPARCELAS = Format(XLF_VLPARCELAS + CDbl(TxtVlParcela.Text), "standard")
            If XLF_VLPARCELAS > CDbl(LblVlTotalNotaFiscal.Caption) Then
                MsgBox "A soma da Parcelas é Superior ao Total da Nota", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            If XLF_VLPARCELAS = CDbl(LblVlTotalNotaFiscal.Caption) Then
                CmdInserirCondPag.Enabled = False
            Else
                CmdInserirCondPag.Enabled = True
            End If
        End If
    End If
    'grava
    If XFT_CONDPAGAMENTO = "I" Then
        If ChkUnica.Value = 1 Then
            XLT_Unica = "U"
        Else
            XLT_Unica = "N"
        End If
        subInsereRegistroVetor Array(LblNParcela.Caption, FunCodParcela(LblNParcela.Caption, XLT_Unica), _
                                     DtpDtVencimento.Value, TxtVlParcela.Text, _
                                     XLT_Unica, "", XFT_CONDPAGAMENTO), _
            VFX_CONDPAGAMENTO, TDBGrid2
    ElseIf XFT_CONDPAGAMENTO = "A" Then
        If ChkUnica.Value = 1 Then
            TDBGrid2.Columns("Unica").Text = "U"
            TDBGrid2.Columns("Nº Parcela").Text = "Parcela Única" 'funCodParcela(LblNParcela.Caption, "U")
            'CmdInserirCondPag.Enabled = False
        Else
            TDBGrid2.Columns("Unica").Text = "N"
            TDBGrid2.Columns("Nº Parcela").Text = FunCodParcela(LblNParcela.Caption, "N")
            'CmdInserirCondPag.Enabled = True
        End If
        TDBGrid2.Columns("Cód.").Text = LblNParcela.Caption
        TDBGrid2.Columns("Data Vencimento").Text = DtpDtVencimento.Value
        TDBGrid2.Columns("Valor da Parcela").Text = TxtVlParcela.Text
        TDBGrid2.Update
    End If
    PanCadCondPag.Enabled = False
    PanCadCondPag.Visible = False
    TabEntradaMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid2.Enabled = True
    TDBGrid2.SetFocus
End Sub
Private Sub CmdConfirmaFob_Click()
    Dim XLT_UNICAFOB As String
    Dim XLF_VLPARCFOB As Double
    'verificações
    If DtpDtVencFob.Value < DtpEmissaoFob.Value Then
        MsgBox "Data de Vencimento Anterior a Data de Emissão", vbCritical + vbOKOnly, "ATENÇÃO"
        DtpDtVencFob.Value = DtpEmissaoFob.Value
        DtpDtVencFob.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlParcFob.Text) Then
        MsgBox "Valor da Parcela tem de ser Numerico", vbCritical + vbOKOnly, "ATENÇÃO"
        TxtVlParcFob.Text = 0
        TxtVlParcFob.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlParcFob.Text) > CDbl(LblVlTotPagFob.Caption) Then
        MsgBox "Valor da Parcela não pode ser maior que o valor total do frete.", vbCritical + vbOKOnly, "ATENÇÃO"
        TxtVlParcFob.SetFocus
        Exit Sub
    End If
    'checa para ver se total de parcelar é superior a total da nota
    If CDbl(TxtVlParcFob.Text) = CDbl(LblVlTotPagFob.Caption) Then
        ChkUnicaFob.Value = 1
    Else
        ChkUnicaFob.Value = 0
    End If
    If ChkUnicaFob = 1 Then
        TDBGrid3.MoveFirst
        VFX_CONDPAGFOB.ReDim 0, 0, 0, TDBGrid3.Columns.Count
        VFX_CONDPAGFOB.Clear
        TDBGrid3.Array = VFX_CONDPAGFOB
        TDBGrid3.ReBind
    Else
        XGI_INDICE = 0
        If VFX_CONDPAGFOB(XGI_INDICE, 4) <> "U" Then
            For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                If VFX_CONDPAGFOB(XGI_INDICE, 0) <> PanCondPagFob.Tag Then
                    XLF_VLPARCFOB = XLF_VLPARCFOB + VFX_CONDPAGFOB(XGI_INDICE, 3)
                End If
            Next
            XLF_VLPARCFOB = XLF_VLPARCFOB + CDbl(TxtVlParcFob.Text)
            If XLF_VLPARCFOB > CDbl(LblVlTotPagFob.Caption) Then
                MsgBox "A soma da Parcelas é Superior ao Total da Nota", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            If XLF_VLPARCFOB = CDbl(LblVlTotPagFob.Caption) Then
                CmdInserirCondPagFob.Enabled = False
            Else
                CmdInserirCondPagFob.Enabled = True
            End If
        End If
    End If
    'grava
    If XFT_CONDPAGFOB = "I" Then
        If ChkUnicaFob.Value = 1 Then
            XLT_UNICAFOB = "U"
            'CmdInserirCondPagFob.Enabled = False
        Else
            XLT_UNICAFOB = "N"
            'CmdInserirCondPagFob.Enabled = True
        End If
        subInsereRegistroVetor Array(LblNumParcelaFob.Caption, FunCodParcela(LblNumParcelaFob.Caption, XLT_UNICAFOB), _
                                     DtpDtVencFob.Value, TxtVlParcFob.Text, _
                                     XLT_UNICAFOB, XFT_CONDPAGFOB), _
            VFX_CONDPAGFOB, TDBGrid3
    ElseIf XFT_CONDPAGFOB = "A" Then
        If ChkUnicaFob.Value = 1 Then
            TDBGrid3.Columns("Unica").Text = "U"
            TDBGrid3.Columns("Nº Parcela").Text = "Parcela Única" 'funCodParcela(LblNumParcelaFob.Caption, "U")
            'CmdInserirCondPagFob.Enabled = False
        Else
            TDBGrid3.Columns("Unica").Text = "N"
            TDBGrid3.Columns("Nº Parcela").Text = FunCodParcela(LblNumParcelaFob.Caption, "N")
            'CmdInserirCondPagFob.Enabled = True
        End If
        TDBGrid3.Columns("Cód.").Text = LblNumParcelaFob.Caption
        TDBGrid3.Columns("Data Vencimento").Text = DtpDtVencFob.Value
        TDBGrid3.Columns("Valor da Parcela").Text = TxtVlParcFob.Text
        TDBGrid3.Update
    End If
    PanCondPagFob.Enabled = False
    PanCondPagFob.Visible = False
    TabEntradaMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid3.Enabled = True
    TDBGrid3.SetFocus
    
End Sub
Private Sub CmdConfirmarItem_Click()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    
'===================================================================================================
'VERIFICA INFORMAÇÕES DOS ITENS
    mskCodMaterial.PromptInclude = False
    If Len(Trim((mskCodMaterial.Text))) = 0 Then
        MsgBox "O Material é Obrigatório", vbCritical, "ATENÇÃO"
        mskCodMaterial.PromptInclude = True
        mskCodMaterial.SetFocus
        Exit Sub
    End If
    mskCodMaterial.PromptInclude = True
    If Len(Trim(CboUnidadeFornecimento.Text)) = 0 Then
        MsgBox "A Unidade de Fornecimento é Obrigatório", vbCritical, "ATENÇÃO"
        CboUnidadeFornecimento.SetFocus
        Exit Sub
    End If
    If Len(Trim(TxtVlUnitarioItem.Text)) = 0 Then
        MsgBox "O Valor Unitário é Obrigatório", vbCritical, "ATENÇÃO"
        TxtVlUnitarioItem.SetFocus
        Exit Sub
    End If
    If Len(Trim(TxtVlQuantidadeItem.Text)) = 0 Then
        MsgBox "A Quantidade é Obrigatória", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlUnitarioItem.Text) Then
        MsgBox "Valor Unitário deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlUnitarioItem.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlQuantidadeItem.Text) Then
        MsgBox "Quantidade deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlQuantidadeItem.Text) = 0 Then
        MsgBox "A Quantidade tem de Ser maior que 0(Zero)", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlUnitarioItem.Text) = 0 Then
        MsgBox "O Valor Unitário tem de Ser maior que 0(Zero)", vbCritical, "ATENÇÃO"
        TxtVlUnitarioItem.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlIpiItem.Text) Then
        MsgBox "Valor do IPI deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlIpiItem.SetFocus
        Exit Sub
    End If
'===================================================================================================
'CASO SEJA FATURA CONSIGNAÇÃO, VERIFICA SE NOVO VALOR É MAIOR QUE VALOR INFORMADO
    If XFT_ESTOQUEENTRADA = 7 Then
        If CDbl(VFX_ITENS(PanCadItem.Tag, 4)) < CDbl(FunNuloVal(TxtVlQuantidadeItem.Text)) Then
            MsgBox "A quantidade não pode ser Superior a quantidade Utilizada", _
            vbCritical, "ATENÇÃO"
            TxtVlQuantidadeItem.SetFocus
            Exit Sub
        End If
    End If
'===================================================================================================
'verifica se item ja cadastrado
    If XFT_ITENSMATERIAIS = "I" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If FunNuloVal(VFX_ITENS(XGI_INDICE, 9)) = FunNuloVal(DatMateriais.Recordset!mate_cd_Reduzido) And _
               FunNuloVal(VFX_ITENS(XGI_INDICE, 7)) = FunNuloVal(CboFabricante.BoundText) And _
               FunNulo(VFX_ITENS(XGI_INDICE, 3)) = CboUnidadeFornecimento.BoundText Then
                MsgBox "Item Já Cadastrado", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        Next
    End If
'===================================================================================================
'CHECA SALDO DO MATERIAL
    If XInserir = "A" Then
        XLF_QTDNORMAL = 0
        XLF_QTDDOADO = 0
        XLF_QTDCONSIGNADO = 0
        If XFT_ESTOQUEENTRADA = "3" Then
            XLF_QTDCONSIGNADO = CDbl(TxtVlQuantidadeItem.Text)
        ElseIf XFT_ESTOQUEENTRADA = "2" Then
            XLF_QTDDOADO = CDbl(TxtVlQuantidadeItem.Text)
        Else
            XLF_QTDNORMAL = CDbl(TxtVlQuantidadeItem.Text)
        End If
        If funChecaSaldo("E", _
                         DtpEntrega.Value, _
                         DtpEntrega.Value, _
                         XFT_CODALMOXARIFADO, _
                         CLng(Chave), _
                         TDBGrid1.Columns("Cod. Material"), _
                         TDBGrid1.Columns("Nome Generico"), _
                         TDBGrid1.Columns("Un. Forn"), _
                         TDBGrid1.Columns("CodReduzido"), _
                         XLF_QTDNORMAL, _
                         XLF_QTDDOADO, _
                         XLF_QTDCONSIGNADO) Then
            TxtVlQuantidadeItem.SetFocus
            Exit Sub
        End If
    End If
'===================================================================================================
'grava
    If XFT_ITENSMATERIAIS = "I" Then
        subInsereRegistroVetor Array( _
            Format(DatMateriais.Recordset!mate_cd_Reduzido, "00000") & "-" & DatMateriais.Recordset!mate_nr_Digito, _
            FunNulo(DatMateriais.Recordset!mate_tx_NomeGenerico), _
            CboFabricante.Text, _
            CboUnidadeFornecimento.BoundText, _
            TxtVlQuantidadeItem.Text, _
            TxtVlUnitarioItem.Text, _
            TxtVlIpiItem.Text, _
            CboFabricante.BoundText, _
            FunNulo(DatMateriais.Recordset!mate_cd_Estoque), _
            FunNulo(DatMateriais.Recordset!mate_cd_Reduzido), _
            XFT_ITENSMATERIAIS, _
            XFF_IPI, _
            "", _
            FunNulo(DatMateriais.Recordset.Fields("cate_cd_Categoria")), _
            XFT_NATITEM, _
            "", _
            "", _
            "", _
            "", _
            ""), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        TDBGrid1.Columns("CodFabricante").Text = CboFabricante.BoundText
        TDBGrid1.Columns("Fabricante").Text = CboFabricante.Text
        TDBGrid1.Columns("Un. Forn").Text = CboUnidadeFornecimento.BoundText
        TDBGrid1.Columns("Vl Unit.").Text = TxtVlUnitarioItem.Text
        TDBGrid1.Columns("Qtd.").Text = TxtVlQuantidadeItem.Text
        TDBGrid1.Columns("Vl Ipi").Text = TxtVlIpiItem.Text
        TDBGrid1.Columns("PercIpi").Text = XFF_IPI
        TDBGrid1.Columns("Situacao").Text = XFT_ITENSMATERIAIS
        TDBGrid1.Update
    End If
    subAtualizaTotalItem
    PanCadItem.Enabled = False
    PanCadItem.Visible = False
    TabEntradaMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    TDBGrid1.SetFocus
    If CmdInserirItem.Enabled Then CmdInserirItem.SetFocus
    XFB_ITEM = True
    If VFX_ITENS.UpperBound(1) >= 0 Then TabEntradaMateriais.TabEnabled(4) = True
End Sub
' Cancela operacao
Private Sub CmdDesistir_Click()
    Unload Me
End Sub
Private Sub CmdExcluirCondPagFob_Click()
    Dim XLF_VLPARCFOB As Double
    If VFX_CONDPAGFOB(0, 0) <> Empty Then
        If TDBGrid3.Bookmark < VFX_CONDPAGFOB.UpperBound(1) Then
            MsgBox "Esta não é a Ultima Parcela", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Sub
        End If
        If FunNulo(LblNFiscalFobFin) <> "" Then
            If FunNulo(TDBGrid3.Columns("Duplicata")) <> "" Then
                If FunDescAcres(TDBGrid3.Columns("Duplicata")) Then Exit Sub
                If FunDuplRealizada(TDBGrid3.Columns("Duplicata")) Then Exit Sub
            End If
        End If
        If MsgBox("Confirma Exclusão?", vbYesNo + vbQuestion + vbApplicationModal, "EXCLUSÃO") = vbYes Then
            If VFX_CONDPAGFOB.UpperBound(1) = 0 Then
                VFX_CONDPAGFOB.ReDim 0, 0, 0, TDBGrid3.Columns.Count
                VFX_CONDPAGFOB.Clear
                TDBGrid3.Array = VFX_CONDPAGFOB
                TDBGrid3.ReBind
                CmdInserirCondPagFob.Enabled = True
            Else
                TDBGrid3.Delete
                For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                    XLF_VLPARCFOB = XLF_VLPARCFOB + VFX_CONDPAGFOB(XGI_INDICE, 3)
                Next
                If XLF_VLPARCFOB = CDbl(FunNuloVal(LblVlTotPagFob.Caption)) Then
                    CmdInserirCondPagFob.Enabled = False
                Else
                    CmdInserirCondPagFob.Enabled = True
                End If
            End If
        End If
    End If
End Sub
Private Sub CmdExclui_Click()
    Dim XLI_Indice0 As Integer
    Dim XLI_Indice1 As Integer
    Dim XLB_EXISTE As Boolean
    If LstAfSelecionadas.SelCount > 0 Then
        XLI_Indice1 = -1
        For XLI_Indice0 = 0 To LstAfSelecionadas.ListCount - 1
            XLI_Indice1 = XLI_Indice1 + 1
            If LstAfSelecionadas.Selected(XLI_Indice1) Then
                LstAfSelecionadas.RemoveItem XLI_Indice1
                XLI_Indice1 = XLI_Indice1 - 1
            End If
        Next
    End If
    If LstAfSelecionadas.ListCount > 0 Then
        subAlimentaItensAF
        If LstAfSelecionadas.ListCount = 1 Then
            SubAlimentaAF
            subAlimentaCondPagAf
        Else
            VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
            VFX_CONDPAGAMENTO.Clear
            TDBGrid2.Array = VFX_CONDPAGAMENTO
            TDBGrid2.ReBind
        End If
    Else
        VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
        VFX_ITENS.Clear
        Set TDBGrid1.Array = VFX_ITENS
        TDBGrid1.ReBind
        VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
        VFX_CONDPAGAMENTO.Clear
        TDBGrid2.Array = VFX_CONDPAGAMENTO
        TDBGrid2.ReBind
    End If
End Sub
Private Sub CmdExcluirCondPag_Click()
    Dim XLF_VLPARCELAS As Double
    If VFX_CONDPAGAMENTO(0, 0) <> Empty Then
        If TDBGrid2.Bookmark < VFX_CONDPAGAMENTO.UpperBound(1) Then
            MsgBox "Esta não é a Ultima Parcela", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Sub
        End If
        If FunNulo(lblNotaFiscalFin) <> "" Then
            If FunNulo(TDBGrid2.Columns("Duplicata")) <> "" Then
                If FunDescAcres(TDBGrid2.Columns("Duplicata")) Then Exit Sub
                If FunDuplRealizada(TDBGrid2.Columns("Duplicata")) Then Exit Sub
            End If
        End If
        If MsgBox("Confirma Exclusão?", vbYesNo + vbQuestion + vbApplicationModal, "EXCLUSÃO") = vbYes Then
            If VFX_CONDPAGAMENTO.UpperBound(1) = 0 Then
                VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
                VFX_CONDPAGAMENTO.Clear
                TDBGrid2.Array = VFX_CONDPAGAMENTO
                TDBGrid2.ReBind
                CmdInserirCondPag.Enabled = True
            Else
                TDBGrid2.Delete
                For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                    XLF_VLPARCELAS = XLF_VLPARCELAS + VFX_CONDPAGAMENTO(XGI_INDICE, 3)
                Next
                If XLF_VLPARCELAS = CDbl(LblVlTotalNotaFiscal.Caption) Then
                    CmdInserirCondPag.Enabled = False
                Else
                    CmdInserirCondPag.Enabled = True
                End If
            End If
        End If
    End If
End Sub
Private Sub CmdExcluirItem_Click()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    Dim XLO_CONSIGNACAO As ADODB.Recordset
    
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    If XFT_ESTOQUEENTRADA = 3 And XFL_CODIGOENTRADA <> -1 Then
        XGT_SQL = "SELECT * FROM Consignacoes WHERE enma_nr_Ordem=" & XFL_CODIGOENTRADA & _
        " AND iten_cd_Codigo=" & TDBGrid1.Columns("CodItem")
        SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico
        If Not XLO_CONSIGNACAO.EOF Then
            If XLO_CONSIGNACAO.Fields("cons_vl_QuantFaturado").Value <> 0 Then
                MsgBox "Não é possível alterar os dados do Item, pois já existe fatura", vbCritical + vbOKOnly + vbApplicationModal, "ATENÇÃO"
                XLO_CONSIGNACAO.Close
                Exit Sub
            End If
        End If
        XLO_CONSIGNACAO.Close
    End If
    If TDBGrid1.Columns("Situacao").Text <> "E" Then
        '===================================================================================================
        'CHECA SALDO DO MATERIAL
            If XInserir = "A" Then
                XLF_QTDNORMAL = 0
                XLF_QTDDOADO = 0
                XLF_QTDCONSIGNADO = 0
                If XFT_ESTOQUEENTRADA = "3" Then
                    XLF_QTDCONSIGNADO = CDbl(TDBGrid1.Columns("Qtd."))
                ElseIf XFT_ESTOQUEENTRADA = "2" Then
                    XLF_QTDDOADO = CDbl(TDBGrid1.Columns("Qtd."))
                Else
                    XLF_QTDNORMAL = CDbl(TDBGrid1.Columns("Qtd."))
                End If
                If funChecaSaldo("*E", _
                                 DtpEntrega.Value, _
                                 DtpEntrega.Value, _
                                 XFT_CODALMOXARIFADO, _
                                 CLng(Chave), _
                                 TDBGrid1.Columns("Cod. Material"), _
                                 TDBGrid1.Columns("Nome Generico"), _
                                 TDBGrid1.Columns("Un. Forn"), _
                                 TDBGrid1.Columns("CodReduzido"), _
                                 XLF_QTDNORMAL, _
                                 XLF_QTDDOADO, _
                                 XLF_QTDCONSIGNADO) Then
                    Exit Sub
                End If
            End If
        '===================================================================================================
        If MsgBox("Confirma Exclusão ?", vbYesNo + vbQuestion + _
           vbApplicationModal + vbDefaultButton2, "EXCLUSÃO") = vbYes Then
            If TDBGrid1.Columns("Situacao").Text <> "I" And XInserir <> "I" Then
                TDBGrid1.Columns("Situacao").Text = "E"
                TDBGrid1.Update
            Else
                'Se excluir o último item, desativa a aba de condições de pagamento
                If VFX_ITENS.UpperBound(1) = 0 Then
                    TabEntradaMateriais.TabEnabled(4) = False
                End If
                subRemoveRegistroVetor VFX_ITENS, TDBGrid1
            End If
            subAtualizaTotalItem
        End If
    Else
        If MsgBox("Item Excluido, Confirma Recuperação do Item ?", vbYesNo + vbQuestion + _
           vbApplicationModal + vbDefaultButton2, "EXCLUSÃO") = vbYes Then
            TDBGrid1.Columns("Situacao").Text = " "
            TDBGrid1.Update
            subAtualizaTotalItem
        End If
    End If
    XFB_ITEM = True
    Exit Sub
ErroExcluir:
    funTrataErros (ComMensagem)
    Resume Next
End Sub
Private Sub CmdExcluiTodos_Click()
    LstAfSelecionadas.Clear
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
    VFX_ITENS.Clear
    TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    subAtualizaTotalItem
    VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
    VFX_CONDPAGAMENTO.Clear
    TDBGrid2.Array = VFX_CONDPAGAMENTO
    TDBGrid2.ReBind
End Sub
Private Sub CmdInserirCondPagFob_Click()
    XFT_CONDPAGFOB = "I"
    ChkUnicaFob.Value = 0
    PanCondPagFob.Tag = ""
    PanCondPagFob.Visible = True
    PanCondPagFob.Enabled = True
    LblVlTotPagFob.Caption = FunFormtCasaDesc(TxtVlFreteFob.Text, 2)
    If VFX_CONDPAGFOB(0, 0) = Empty Then
        LblNumParcelaFob.Caption = "A"
        DtpDtVencFob.Value = DtpEntrega.Value
    Else
        If VFX_CONDPAGFOB.UpperBound(1) = 0 Then
            LblNumParcelaFob.Caption = "B"
        Else
            LblNumParcelaFob.Caption = Chr(VFX_CONDPAGFOB.UpperBound(1) + 66)
        End If
        DtpDtVencFob.Value = VFX_CONDPAGFOB(VFX_CONDPAGFOB.UpperBound(1), 2)
        DtpDtVencFob.Value = DtpDtVencFob.Value + 30
    End If
    XFF_VLCODPAGFOB = 0
    For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
        XFF_VLCODPAGFOB = XFF_VLCODPAGFOB + CDbl(VFX_CONDPAGFOB(XGI_INDICE, 3))
    Next
    TxtVlParcFob.Text = CDbl(LblVlTotPagFob.Caption) - XFF_VLCODPAGFOB
    TxtVlParcFob.Text = FunFormtCasaDesc(TxtVlParcFob.Text, 0)
    DtpDtVencFob.SetFocus
    TabEntradaMateriais.Enabled = False
    CmdGravar.Enabled = False
    CmdDesistir.Enabled = False
End Sub

Private Sub CmdInclui_Click()
    Dim XLI_Indice0 As Integer
    Dim XLI_Indice1 As Integer
    Dim XLB_EXISTE As Boolean
    
    If LstAF.SelCount > 0 Then
        For XLI_Indice0 = 0 To LstAF.ListCount - 1
            If LstAF.Selected(XLI_Indice0) Then
                LstAF.ListIndex = XLI_Indice0
                XLB_EXISTE = False
                For XLI_Indice1 = 0 To LstAfSelecionadas.ListCount - 1
                    LstAfSelecionadas.ListIndex = XLI_Indice1
                    If LstAF.Text = LstAfSelecionadas.Text Then
                        XLB_EXISTE = True
                        Exit For
                    End If
                Next
                If Not XLB_EXISTE Then
                    LstAfSelecionadas.AddItem LstAF.Text
                End If
            End If
        Next
    End If
    
    If LstAfSelecionadas.ListCount > 0 Then
        subAlimentaItensAF
        If LstAfSelecionadas.ListCount = 1 Then
            SubAlimentaAF
            subAlimentaCondPagAf
        Else
            VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
            VFX_CONDPAGAMENTO.Clear
            CmdInserirCondPag.Enabled = True
            TDBGrid2.Array = VFX_CONDPAGAMENTO
            TDBGrid2.ReBind
        End If
    End If
End Sub

Private Sub CmdInserirCondPag_Click()
    XFT_CONDPAGAMENTO = "I"
    ChkUnica.Value = 0
    PanCadCondPag.Tag = ""
    PanCadCondPag.Visible = True
    PanCadCondPag.Enabled = True
    LblVlTotNotaCondPag.Caption = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 2)
    If VFX_CONDPAGAMENTO(0, 0) = Empty Then
        LblNParcela.Caption = "A"
        DtpDtVencimento.Value = DtpEntrega.Value
    Else
        If VFX_CONDPAGAMENTO.UpperBound(1) = 0 Then
            LblNParcela.Caption = "B"
        Else
            LblNParcela.Caption = Chr(VFX_CONDPAGAMENTO.UpperBound(1) + 66)
        End If
        DtpDtVencimento.Value = VFX_CONDPAGAMENTO(VFX_CONDPAGAMENTO.UpperBound(1), 2)
        DtpDtVencimento.Value = DtpDtVencimento.Value + 30
    End If
    XFF_VLCODPAG = 0
    For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
        XFF_VLCODPAG = XFF_VLCODPAG + CDbl(VFX_CONDPAGAMENTO(XGI_INDICE, 3))
    Next
    TxtVlParcela.Text = CDbl(LblVlTotNotaCondPag.Caption) - XFF_VLCODPAG
    TxtVlParcela.Text = FunFormtCasaDesc(TxtVlParcela.Text, 0)
    DtpDtVencimento.SetFocus
    TabEntradaMateriais.Enabled = False
    CmdGravar.Enabled = False
    CmdDesistir.Enabled = False
End Sub
Private Sub CmdIncluiTodos_Click()
    Dim XLI_Indice0 As Integer
    Dim XLI_Indice1 As Integer
    Dim XLB_EXISTE As Boolean
    For XLI_Indice0 = 0 To LstAF.ListCount - 1
        LstAF.ListIndex = XLI_Indice0
        XLB_EXISTE = False
        For XLI_Indice1 = 0 To LstAfSelecionadas.ListCount - 1
            LstAfSelecionadas.ListIndex = XLI_Indice1
            If LstAF.Text = LstAfSelecionadas.Text Then
                XLB_EXISTE = True
                Exit For
            End If
        Next
        If Not XLB_EXISTE Then
            LstAfSelecionadas.AddItem LstAF.Text
        End If
    Next
    If LstAfSelecionadas.ListCount > 0 Then
        subAlimentaItensAF
        If LstAfSelecionadas.ListCount = 1 Then
            subAlimentaCondPagAf
        Else
            VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
            VFX_CONDPAGAMENTO.Clear
            TDBGrid2.Array = VFX_CONDPAGAMENTO
            TDBGrid2.ReBind
        End If
    End If
End Sub
Private Sub CmdInserirItem_Click()
    XFT_ITENSMATERIAIS = "I"
    SubAjustaPainelCategoria "", pCategoriaNivel
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    mskCodMaterial.Text = "     - "
    CboMaterial.BoundText = ""
    XFT_UNIITEM = ""
    LblFabricante.Enabled = False
    CboFabricante.BoundText = ""
    CboFabricante.Enabled = False
    If XFT_ESTOQUEENTRADA <> 1 Then
        LblFabricante.Enabled = False
        LblFabricante.Visible = False
        cmdLimpaFabricante.Enabled = False
        cmdLimpaFabricante.Visible = False
        CboFabricante.Enabled = False
        CboFabricante.Visible = False
    End If
    cmdLimpaFabricante.Enabled = False
    TxtVlQuantidadeItem.Text = FunFormtCasaDesc("0", 0)
    TxtVlQuantidadeItem.Enabled = False
    LblQuantidadeItem.Enabled = False
    TxtVlUnitarioItem.Text = FunFormtCasaDesc("0", 0)
    TxtVlUnitarioItem.Enabled = False
    LblVlUnitarioItem.Enabled = False
    TxtVlIpiItem.Text = FunFormtCasaDesc("0", 2)
    TxtVlIpiItem.Enabled = False
    TxtPercIPIitem.Enabled = False
    CboUnidadeFornecimento.BoundText = ""
    CboUnidadeFornecimento.Enabled = False
    LblUnidadeFornecimentoItem.Enabled = False
    LblVlIpiItem.Enabled = False
    TxtVlIpiItem.Enabled = False
    lblPercIPI.Enabled = False
    TxtPercIPIitem.Enabled = False
    If XFT_ESTOQUEENTRADA <> "1" And XFT_ESTOQUEENTRADA <> "7" Then
        TxtVlIpiItem.Visible = False
        LblVlIpiItem.Visible = False
        lblPercIPI.Visible = False
        TxtPercIPIitem.Visible = False
    End If
    TabEntradaMateriais.Enabled = False
    PanCategoria.Enabled = True
    LblCodMaterial.Enabled = True
    mskCodMaterial.Enabled = True
    CboMaterial.Enabled = True
    For XGI_INDICE = 0 To pCategoriaNivel
        LblNivel(XGI_INDICE).Enabled = True
    Next
    CmdGravar.Enabled = False
    CmdDesistir.Enabled = False
    CmdConfirmarItem.Enabled = False
    mskCodMaterial.SetFocus
End Sub
Private Sub CmdLimpaCrDestino_Click()
    CboCrDestino.BoundText = ""
End Sub
Private Sub cmdLimpaFabricante_Click()
    CboFabricante.BoundText = ""
End Sub
Private Sub CmdLimpaFornecedorFob_Click()
    CboFornFob.BoundText = ""
End Sub
Private Sub CmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub
Private Sub CmdLimpaNatOperacao_Click()
    CboNaturezaOperacao.BoundText = ""
End Sub
Private Sub CmdSairCondPag_Click()
    PanCadCondPag.Visible = False
    PanCadCondPag.Enabled = False
    TabEntradaMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid2.Enabled = True
    TDBGrid2.SetFocus
End Sub
Private Sub CmdSairFob_Click()
    PanCondPagFob.Visible = False
    PanCondPagFob.Enabled = False
    TabEntradaMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid3.Enabled = True
    TDBGrid3.SetFocus
End Sub
'Sair do formulario de cadastramento
Private Sub CmdSairItem_Click()
    PanCadItem.Visible = False
    PanCadItem.Enabled = False
    TabEntradaMateriais.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
End Sub



Private Sub DtpEntrega_Change()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    Dim XLD_DATALIMITE      As Date
'CHECA SALDO DO MATERIAL
    XFB_CHECASALDO = True
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    If XInserir = "A" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                
                '===================================================================================================
                XLF_QTDNORMAL = 0
                XLF_QTDDOADO = 0
                XLF_QTDCONSIGNADO = 0
                If XFT_ESTOQUEENTRADA = "3" Then
                    XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, 4)
                ElseIf XFT_ESTOQUEENTRADA = "2" Then
                    XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, 4)
                Else
                    XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, 4)
                End If
                If XFD_DATENTRADA > DtpEntrega.Value Then
                    XLD_DATALIMITE = DtpEntrega.Value
                Else
                    XLD_DATALIMITE = XFD_DATENTRADA
                End If
                If funChecaSaldo("E", _
                                 XLD_DATALIMITE, _
                                 DtpEntrega.Value, _
                                 XFT_CODALMOXARIFADO, _
                                 CLng(Chave), _
                                 VFX_ITENS(XGI_INDICE, 0), _
                                 VFX_ITENS(XGI_INDICE, 1), _
                                 VFX_ITENS(XGI_INDICE, 3), _
                                 VFX_ITENS(XGI_INDICE, 9), _
                                 XLF_QTDNORMAL, _
                                 XLF_QTDDOADO, _
                                 XLF_QTDCONSIGNADO) Then
                    XFB_CHECASALDO = False
                    Exit Sub
                End If
            End If
        Next
    End If
End Sub

'Carregando Formulario
Private Sub Form_Load()
    Set Formulario = FrmEntradaMateriais

'seleciona tipo do formulario
    Select Case XFT_ESTOQUEENTRADA

'COMPRA
        Case "1"
            FrmEntradaMateriais.Caption = "Cadastro de Nota Fiscal de Compra"
            TabEntradaMateriais.TabsPerRow = 3
            XFT_NATITEM = "N"
            LblNLoteFinanceiro.Caption = "Nº Lote Financeiro:"
            cboFornecedor(1).Enabled = False
            cboFornecedor(1).Visible = False
            LblFornecedor(1).Visible = False

'DOAÇAO
        Case "2"
            FrmEntradaMateriais.Caption = "Cadastro de Notas Fiscal de Doação"
            TabEntradaMateriais.TabVisible(0) = False
            TabEntradaMateriais.TabEnabled(0) = False
            TabEntradaMateriais.TabVisible(2) = False
            TabEntradaMateriais.TabEnabled(2) = False
            TabEntradaMateriais.TabVisible(4) = False
            TabEntradaMateriais.TabEnabled(4) = False
            TabEntradaMateriais.TabVisible(5) = False
            TabEntradaMateriais.TabEnabled(5) = False
            TabEntradaMateriais.TabsPerRow = 2
            XFT_NATITEM = "D"
            LblNLoteFinanceiro.Caption = "Nº Lote Contabil:"
            LblSituacao.Enabled = False
            LblSituacao.Visible = False
            OptNormal.Enabled = False
            OptNormal.Visible = False
            OptPendente.Enabled = False
            OptPendente.Visible = False
            TDBGrid1.Columns("Fabricante").Visible = False
            TDBGrid1.Columns("Fabricante").AllowSizing = False
            TDBGrid1.Columns("Vl Ipi").Visible = False
            TDBGrid1.Columns("Vl Ipi").AllowSizing = False
            TDBGrid1.Columns("Nome Generico").Width = 3700
            'PanCrDestino.Enabled = False
            'PanCrDestino.Visible = False

'CONSIGNAÇÃO REMESSA
        Case "3"
            FrmEntradaMateriais.Caption = "Cadastro de Nota Fiscal de Remessa de Consignação"
            TabEntradaMateriais.TabVisible(0) = False
            TabEntradaMateriais.TabEnabled(0) = False
            TabEntradaMateriais.TabVisible(2) = False
            TabEntradaMateriais.TabEnabled(2) = False
            TabEntradaMateriais.TabVisible(4) = False
            TabEntradaMateriais.TabEnabled(2) = False
            TabEntradaMateriais.TabVisible(5) = False
            TabEntradaMateriais.TabEnabled(5) = False
            TabEntradaMateriais.TabsPerRow = 2
            XFT_NATITEM = "C"
            LblNLoteFinanceiro.Caption = "Nº Lote Contabil:"
            LblSituacao.Enabled = False
            LblSituacao.Visible = False
            OptNormal.Enabled = False
            OptNormal.Visible = False
            OptPendente.Enabled = False
            OptPendente.Visible = False
            TDBGrid1.Columns("Fabricante").Visible = False
            TDBGrid1.Columns("Fabricante").AllowSizing = False
            TDBGrid1.Columns("Vl Ipi").Visible = False
            TDBGrid1.Columns("Vl Ipi").AllowSizing = False
            TDBGrid1.Columns("Nome Generico").Width = 3700
            PanCrDestino.Enabled = False
            PanCrDestino.Visible = False

'FATURA DE CONSIGNAÇÃO
        Case "7"
            FrmEntradaMateriais.Caption = "Cadastro de Faturas de Consignação"
            XFT_NATITEM = "C"
            TabEntradaMateriais.TabVisible(0) = False
            TabEntradaMateriais.TabEnabled(0) = False
            TabEntradaMateriais.TabVisible(5) = False
            TabEntradaMateriais.TabEnabled(5) = False
            TabEntradaMateriais.TabsPerRow = 4
            LblSituacao.Enabled = False
            OptNormal.Enabled = False
            OptPendente.Enabled = False
            ChkFrete.Enabled = False
            ChkFrete.Visible = False
            TDBGrid1.Columns("Fabricante").Visible = False
            TDBGrid1.Columns("Fabricante").AllowSizing = False
            TDBGrid1.Columns("Vl Ipi").Width = 900
            TDBGrid1.Columns(19).Visible = True
            TDBGrid1.Columns(19).AllowSizing = True
            TDBGrid1.Columns("Nome Generico").Width = 2500
            PanCrDestino.Enabled = False
            PanCrDestino.Visible = False
            CmdInserirItem.Enabled = False
    End Select

'ARMAZENA O CODIGO DA ENTRADA DE MATERIAL
    XFL_CODIGOENTRADA = Chave

'SELECIONO AS TABELAS AUXILIARES
'TIPO DE DOCUMENTO
    If XFT_ESTOQUEENTRADA = 2 Then 'Doação
        XGT_SQL = "SELECT * FROM TipoDocumentos WHERE tido_tx_Estoque='1' " & _
                    " ORDER BY tido_tx_Descricao"
    Else
        XGT_SQL = "SELECT * FROM TipoDocumentos WHERE tido_tx_Estoque='1' " & _
                    " AND (tido_tx_sigla <> 'NFDO' or tido_tx_sigla is null)  ORDER BY tido_tx_Descricao"
    End If
    subConectarControleDadosNV DatTipoDocumento, XGT_SQL, Estatico
    
'NATUREZA DA OPERAÇÃO
    XGT_SQL = "SELECT * FROM NaturezaOperacoes ORDER BY naop_tx_Generico"
    subConectarControleDadosNV DatNaturezaOperacao, XGT_SQL, Estatico

'MATERIAIS
    'XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
    'Cássio 28/01/2015
    'A consulta anterior repetia o material para cada saldo do centro de custo
    XGT_SQL = "SELECT * FROM ConsESTMateriasComboCompra ORDER BY mate_tx_NomeGenerico"
    
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    
'CATEGORIAS
    XGT_SQL = "SELECT * FROM Categorias ORDER BY cate_tx_Descricao"
    subConectarControleDadosNV DatCategoria, XGT_SQL, Estatico
    
'FABRICANTES
    XGT_SQL = "SELECT * FROM Fabricantes ORDER BY fabr_tx_Fabricante"
    subConectarControleDadosNV DatFabricantes, XGT_SQL, Estatico

'FORNECEDORES
    If XFT_ESTOQUEENTRADA <> "7" Then
        XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                  "WHERE focl_tx_Classe = 'F' AND " & _
                  "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                        "empr_cd_Empresa = " & CStr(PCodEmpresa) & _
                 " ORDER BY focl_tx_fantasia"
    Else
        XGT_SQL = "SELECT DISTINCT * FROM ConsGENFornCli " & _
                  "WHERE focl_tx_Classe = 'F' AND " & _
                  "      (focl_tx_Tipo = '3' or focl_tx_Tipo = '4') AND " & _
                  "      empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                        "focl_cd_FornCli in " & _
                             "(SELECT DISTINCT focl_cd_FornCli FROM Consignacoes "
        If XInserir = "I" Then
            XGT_SQL = XGT_SQL & "WHERE cons_vl_QuantFaturado < cons_vl_QuantEntrada)"
        Else
            XGT_SQL = XGT_SQL & ")"
        End If
        XGT_SQL = XGT_SQL & " ORDER BY focl_tx_fantasia"
    End If
    subConectarControleDadosNV datFornecedor, XGT_SQL, Estatico

'PREPARA PAINEL INFORMATIVO DO MATERIAL
'Valores padrão
    PanCadItem.Height = 2460
    PanCadItem.Top = 1432
    PanCategoria.Height = 540
    LblFabricante.Top = 1020
    CboFabricante.Top = 960
    cmdLimpaFabricante.Top = 960
    LblUnidadeFornecimentoItem.Top = 1380
    CboUnidadeFornecimento.Top = 1320
    LblQuantidadeItem.Top = 1725
    TxtVlQuantidadeItem.Top = 1680
    lblPercIPI.Top = 1380
    TxtPercIPIitem.Top = 1320
    LblVlIpiItem.Top = 1725
    TxtVlIpiItem.Top = 1680
    CmdConfirmarItem.Top = 2040
    CmdSairItem.Top = 2040
    LblVlUnitarioItem.Top = 2100
    TxtVlUnitarioItem.Top = 2040
    PanCadItem.Height = PanCadItem.Height + (pCategoriaNivel * 300)
    PanCadItem.Top = PanCadItem.Top - (pCategoriaNivel * 150)
    PanCategoria.Height = PanCategoria.Height + (pCategoriaNivel * 300)
    LblFabricante.Top = LblFabricante.Top + (pCategoriaNivel * 300)
    CboFabricante.Top = CboFabricante.Top + (pCategoriaNivel * 300)
    cmdLimpaFabricante.Top = cmdLimpaFabricante.Top + (pCategoriaNivel * 300)
    LblUnidadeFornecimentoItem.Top = LblUnidadeFornecimentoItem.Top + (pCategoriaNivel * 300)
    CboUnidadeFornecimento.Top = CboUnidadeFornecimento.Top + (pCategoriaNivel * 300)
    LblVlUnitarioItem.Top = LblVlUnitarioItem.Top + (pCategoriaNivel * 300)
    TxtVlUnitarioItem.Top = TxtVlUnitarioItem.Top + (pCategoriaNivel * 300)
    LblQuantidadeItem.Top = LblQuantidadeItem.Top + (pCategoriaNivel * 300)
    TxtVlQuantidadeItem.Top = TxtVlQuantidadeItem.Top + (pCategoriaNivel * 300)
    LblVlIpiItem.Top = LblVlIpiItem.Top + (pCategoriaNivel * 300)
    TxtVlIpiItem.Top = TxtVlIpiItem.Top + (pCategoriaNivel * 300)
    lblPercIPI.Top = lblPercIPI.Top + (pCategoriaNivel * 300)
    TxtPercIPIitem.Top = TxtPercIPIitem.Top + (pCategoriaNivel * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
    CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)
    
'PEGA ULTIMA ENTRADA
    XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
              XFT_CODALMOXARIFADO & "' AND enma_cd_NaturezaDocumento='" & _
              XFT_ESTOQUEENTRADA & "' ORDER BY enma_dt_Entrada DESC"
    SubQOpenRecordset XFO_ENTRADAMATERIAIS, XGT_SQL, Estatico
    If Not XFO_ENTRADAMATERIAIS.EOF Then
        XFD_ULTENTRADA = XFO_ENTRADAMATERIAIS!enma_dt_Entrada
    Else
        XFD_ULTENTRADA = Date
    End If
    XFO_ENTRADAMATERIAIS.Close
    Set XFO_ENTRADAMATERIAIS = Nothing
    
'SELECIONA A OPERAÇÃO QUE SERÁ REALIZADA - INCLUSÃO OU ALTERAÇÃO
    If XInserir = "I" Then
        FrmEntradaMateriais.Caption = FrmEntradaMateriais.Caption & " - Inclusão"
        subPrepararInsercao
        If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 2 Then
            If MsgBox("É Aplicação Direta?", vbQuestion + vbYesNo, "Aplicação Direta") = vbYes Then

                'PEGA O CENTRO DE CUSTO PARA APLICAÇÃO DIRETA
                XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & _
                PCodEmpresa & " AND cere_tx_tipo = 'A' and cere_tx_status = 'A' ORDER BY cere_tx_Descricao"
                'PCodEmpresa & " AND cere_cd_Pcr <> '" & XFT_CODALMOXARIFADO & "'  AND cere_tx_tipo = 'A' ORDER BY cere_tx_Descricao"
                subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
                XFB_APLICACAODIRETA = True
            Else
                XFB_APLICACAODIRETA = False
            End If
        Else
            XFB_APLICACAODIRETA = False
        End If
        SubDesabilitaCampos
        
        If XFT_ESTOQUEENTRADA = 1 Then
            ChkNAf.Enabled = True
            TxtNumAf.Enabled = True
            ChkNAf.Value = 1
        Else
            ChkNAf.Enabled = False
            TxtNumAf.Enabled = False
            ChkNAf.Value = 0
        End If
    ElseIf XInserir = "A" Then
        FrmEntradaMateriais.Caption = FrmEntradaMateriais.Caption & " - Alteração"
        XFB_ITEM = False
        subPreencheCampos
        PanCodEntrada.Visible = True
    End If
End Sub
'Desabilita os campos em caso de inserção
Sub SubDesabilitaCampos()
    'dados af
    If ChkNAf.Value = 0 Then
        TxtNumAf.Enabled = False
    End If
    FraAF.Enabled = False
    FraAFSelecionadas.Enabled = False
    CmdInclui.Enabled = False
    CmdIncluiTodos.Enabled = False
    CmdExclui.Enabled = False
    CmdExcluiTodos.Enabled = False
    CmdInclui.Picture = ImgIcones.ListImages(2).Picture
    CmdExclui.Picture = ImgIcones.ListImages(4).Picture
    CmdIncluiTodos.Picture = ImgIcones.ListImages(6).Picture
    CmdExcluiTodos.Picture = ImgIcones.ListImages(8).Picture
'=======================================================================================================================
'DADOS DA NOTA
    If XFT_ESTOQUEENTRADA = "1" Then
        TabEntradaMateriais.TabEnabled(1) = False
    End If
    FraNotaFiscal.Enabled = False
    LblNNotaFiscal.Enabled = False
    TxtNNotaFiscal.Enabled = False
    LblSerie.Enabled = False
    TxtSerie.Enabled = False
    LblEntrega.Enabled = False
    DtpEntrega.Enabled = False
    LblEmissao.Enabled = False
    DtpEmissao.Enabled = False
    LblTipoDocumento.Enabled = False
    CboTipoDocumento.Enabled = False
    LblNatOperacao.Enabled = False
    mskNatOperacao.Enabled = False
    CboNaturezaOperacao.Enabled = False
    CmdLimpaNatOperacao.Enabled = False
    LblNLoteFinanceiro.Enabled = False
'=======================================================================================================================
'aplicação direta
    PanCrDestino.Enabled = False
    LblCrDestino.Enabled = False
    MskCrDestino.Enabled = False
    CboCrDestino.Enabled = False
    
'=======================================================================================================================
'Valores
    TabEntradaMateriais.TabEnabled(2) = False
    FraValoresNota.Enabled = False
    FraIcms.Enabled = False
'=======================================================================================================================
'itens
    TabEntradaMateriais.TabEnabled(3) = False
    TDBGrid1.Enabled = False
    CmdInserirItem.Enabled = False
    CmdAlterarItem.Enabled = False
    cmdExcluirItem.Enabled = False
'=======================================================================================================================
'condições de pagamento
    TabEntradaMateriais.TabEnabled(4) = False
    TDBGrid2.Enabled = False
    CmdInserirCondPag.Enabled = False
    CmdAlterarCondPag.Enabled = False
    CmdExcluirCondPag.Enabled = False
'=======================================================================================================================
'frete fob
    TabEntradaMateriais.TabEnabled(5) = False
    FraFreteFob.Enabled = False
    FraIcmsFob.Enabled = False
    FraCondPagFob.Enabled = False
'=======================================================================================================================
'botoes
    CmdGravar.Enabled = False
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    '======================================================! _
    !               PREPARA VETORES                        ! _
    !======================================================!
    'vetor de itens
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.Refresh
    If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 7 Then
        'vetor de condiçoes de pagamento
        VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
        VFX_CONDPAGAMENTO.Clear
        TDBGrid2.Array = VFX_CONDPAGAMENTO
    End If
    If XFT_ESTOQUEENTRADA = 1 Then
        'vetor de cond. pagamento fob
        VFX_CONDPAGFOB.ReDim 0, 0, 0, TDBGrid3.Columns.Count
        VFX_CONDPAGFOB.Clear
        TDBGrid3.Array = VFX_CONDPAGFOB
    End If
    '======================================================! _
    !              DADOS DA AF                             ! _
    !======================================================!
    TxtNumAf.Text = ""
    LstAF.Clear
    LstAfSelecionadas.Clear
    cboFornecedor(0).BoundText = ""
    '======================================================! _
    !              DADOS DA NOTA                           ! _
    !======================================================!
    cboFornecedor(1).BoundText = ""
    TxtNNotaFiscal.Text = ""
    XFT_NOTAANT = TxtNNotaFiscal.Text
    TxtSerie.Text = ""
    DtpEntrega.Value = Date
    DtpEmissao.Value = Date
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            CboTipoDocumento.Text = "NOTA FISCAL"
        Case 2
            CboTipoDocumento.Text = "NOTA FISCAL DOAÇÃO"
        Case 3
            CboTipoDocumento.Text = "NOTA FISCAL REMESSA CONSIGNAÇÃO"
        Case 7
            CboTipoDocumento.Text = "NOTA FISCAL FATURA CONSIGNAÇÃO"
    End Select
    CboNaturezaOperacao.Text = ""
    CboCrDestino.Text = ""
    MskCrDestino.Mask = pPCRmascara
    OptNormal.Value = True
    '======================================================! _
    !              VALORES                                 ! _
    !======================================================!
    LblValMercadoria(0).Caption = FunFormtCasaDesc("0", 0)
    LblValMercadoria(1).Caption = FunFormtCasaDesc("0", 0)
    TxtVlFrete.Text = FunFormtCasaDesc("0", 0)
    TxtVlSeguro.Text = FunFormtCasaDesc("0", 0)
    TxtVlOutrasDespesas.Text = FunFormtCasaDesc("0", 0)
    TxtVlDesconto.Text = FunFormtCasaDesc("0", 0)
    LblValIpi.Caption = FunFormtCasaDesc("0", 2)
    LblVlTotalNotaFiscal.Caption = FunFormtCasaDesc("0", 2)
    TxtTotNF.Text = FunFormtCasaDesc("0", 2)
    TxtVlBaseIcms.Text = FunFormtCasaDesc("0", 2)
    TxtVlIcms.Text = FunFormtCasaDesc("0", 2)
    LblVlTotalIcms.Caption = FunFormtCasaDesc("0", 2)
    ChkFrete.Value = 1
    '======================================================! _
    !                           FOB                        ! _
    !======================================================!
    CboTipoDocFob.Text = "NOTA FISCAL"
    CboFornFob.Text = ""
    TxtNotaFob.Text = ""
    TxtSerieFob.Text = ""
    DtpEmissaoFob.Value = Date
    TxtVlFreteFob.Text = FunFormtCasaDesc("0", 0)
    TxtVlBaseIcmsFob.Text = FunFormtCasaDesc("0", 2)
    TxtPercIcmsFob.Text = FunFormtCasaDesc("0", 2)
    LblVlTotIcmsFob.Caption = FunFormtCasaDesc("0", 2)
End Sub
'PREENCHER CAMPOS NA ALTERAÇÃO
Sub subPreencheCampos()
'VARIAVEIS
    Dim XLL_INDICEGRID  As Integer
    Dim XLT_CODMATERIAL As String
    Dim XLF_VLIPI       As Double
    Dim XLO_ENTRADA     As ADODB.Recordset
    Dim XLO_ALTERACAO   As ADODB.Recordset
    Dim XLO_FINANCEIRO  As ADODB.Recordset
    Dim XLO_NF  As ADODB.Recordset
    
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico

'DADOS DA AF
    PanCodEntrada.Caption = Format(XFL_CODIGOENTRADA, "00000")
    If XLO_ENTRADA!enma_tx_PossuiAF = "S" Then
        ChkNAf.Value = 1
        XGT_SQL = "SELECT * FROM EntradaMateriaisAf WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
        SubQOpenRecordset XLO_ALTERACAO, XGT_SQL, Estatico
        LstAfSelecionadas.Clear
        If XLO_ALTERACAO.RecordCount > 0 Then
            XLO_ALTERACAO.MoveFirst
            Do While Not XLO_ALTERACAO.EOF
                LstAfSelecionadas.AddItem Trim(Str(XLO_ALTERACAO!aufo_cd_Codigo))
                XLO_ALTERACAO.MoveNext
            Loop
        End If
        XLO_ALTERACAO.Close
        Set XLO_ALTERACAO = Nothing
    Else
        ChkNAf.Value = 0
    End If
    cboFornecedor(0).BoundText = FunNulo(XLO_ENTRADA!focl_cd_FornCli)
    cboFornecedor(1).BoundText = FunNulo(XLO_ENTRADA!focl_cd_FornCli)
    If ChkNAf.Value = 1 Then
        subAlimentaListaAF datFornecedor.Recordset!focl_cd_FornCli
    End If
    ChkNAf.Enabled = False
    TxtNumAf.Enabled = False
    cboFornecedor(0).Enabled = False
    cboFornecedor(1).Enabled = False
    FraAF.Enabled = False
    FraAFSelecionadas.Enabled = False
    CmdInclui.Picture = ImgIcones.ListImages(2).Picture
    CmdExclui.Picture = ImgIcones.ListImages(4).Picture
    CmdIncluiTodos.Picture = ImgIcones.ListImages(6).Picture
    CmdExcluiTodos.Picture = ImgIcones.ListImages(8).Picture
    CmdInclui.Enabled = False
    CmdExclui.Enabled = False
    CmdIncluiTodos.Enabled = False
    CmdExcluiTodos.Enabled = False

'DADOS DA NOTA
    TxtNNotaFiscal.Text = FunNulo(XLO_ENTRADA!enma_nr_NotaFiscal)
    XFT_NOTA = TxtNNotaFiscal.Text
    XFT_NOTAANT = TxtNNotaFiscal.Text
    TxtSerie.Text = FunNulo(XLO_ENTRADA!enma_nr_Serie)
    XFT_SERIE = TxtSerie.Text
    DtpEmissao.Value = XLO_ENTRADA!enma_dt_Emissao
    DtpEntrega.Value = XLO_ENTRADA!enma_dt_Entrada
    XFD_DATENTRADA = DtpEntrega.Value
    CboTipoDocumento.BoundText = FunNulo(XLO_ENTRADA!tido_cd_tipodoc)
    DatNaturezaOperacao.Recordset.Find "naop_cd_NaturezaOperacao=" & _
    FunNulo(XLO_ENTRADA!naop_cd_NaturezaOperacao)
    CboNaturezaOperacao.BoundText = DatNaturezaOperacao.Recordset!naop_cd_CodigoReceita
    mskNatOperacao.PromptInclude = False
    mskNatOperacao.Text = DatNaturezaOperacao.Recordset!naop_cd_CodigoReceita
    mskNatOperacao.PromptInclude = True
    If FunNulo(XLO_ENTRADA!enma_tx_AplicacaoDireta) <> "N" Or XFT_ESTOQUEENTRADA = 2 Then 'Aplicação Direta ou Doação
    
        'CENTRO DE CUSTO DESTINO
        subConectarControleDadosNV DatCrDestino, "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & " and cere_tx_status = 'A' and cere_tx_status = 'A' ORDER BY cere_tx_Descricao", Estatico
        
        If Not IsNull(XLO_ENTRADA!cere_cd_PcrSaida) Then
            DatCrDestino.Recordset.Find "cere_cd_Pcr='" & FunNulo(XLO_ENTRADA!cere_cd_PcrSaida) & "'"
            CboCrDestino.BoundText = DatCrDestino.Recordset!cere_cd_estruturado
        End If
        If FunNulo(XLO_ENTRADA!enma_tx_AplicacaoDireta) = "S" Then
            XFB_APLICACAODIRETA = True
        Else
            XFB_APLICACAODIRETA = False
        End If
    Else
        XFB_APLICACAODIRETA = False
    End If
    
    If XFT_ESTOQUEENTRADA = 2 Then 'Doação
        PanCrDestino.Enabled = True
        LblCrDestino.Enabled = True
        MskCrDestino.Enabled = True
        CboCrDestino.Enabled = True
    Else
        PanCrDestino.Enabled = False
        LblCrDestino.Enabled = False
        MskCrDestino.Enabled = False
        CboCrDestino.Enabled = False
    End If
    
    LblNumLoteFinanceiro.Caption = FunNulo(XLO_ENTRADA!enma_nr_NumeroLoteFinanceiro)
    lblNotaFiscalFin.Caption = FunNulo(XLO_ENTRADA!nofi_cd_notafiscal)
    If FunNulo(XLO_ENTRADA!enma_tx_Situacao) = "N" Then
        OptNormal.Value = True
    Else
        OptPendente.Value = True
    End If
    If FunNulo(XLO_ENTRADA!nofi_cd_notafiscal) <> "" Then
        XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal=" & _
        FunNulo(XLO_ENTRADA!nofi_cd_notafiscal)
        SubQOpenRecordset XLO_FINANCEIRO, XGT_SQL, Estatico
        If Not XLO_FINANCEIRO.EOF Then
            'If XLO_FINANCEIRO!nofi_tx_status = "R" Then
            'Status Realizado ou a Nota possui uma devolução
            If XLO_FINANCEIRO!nofi_tx_Status = "R" Or Not IsNull(XLO_FINANCEIRO!nofi_cd_NotaGlosaDev) Then
                'AF
                FraAF.Enabled = False
                FraAFSelecionadas.Enabled = False
                CmdInclui.Enabled = False
                CmdIncluiTodos.Enabled = False
                CmdExclui.Enabled = False
                CmdExcluiTodos.Enabled = False
                CmdInclui.Picture = ImgIcones.ListImages(2).Picture
                CmdExclui.Picture = ImgIcones.ListImages(4).Picture
                CmdIncluiTodos.Picture = ImgIcones.ListImages(6).Picture
                CmdExcluiTodos.Picture = ImgIcones.ListImages(8).Picture
    
                'DADOS DA NOTA
                FraNotaFiscal.Enabled = False
                LblNNotaFiscal.Enabled = False
                TxtNNotaFiscal.Enabled = False
                LblSerie.Enabled = False
                TxtSerie.Enabled = False
                LblEntrega.Enabled = False
                DtpEntrega.Enabled = False
                LblEmissao.Enabled = False
                DtpEmissao.Enabled = False
                LblTipoDocumento.Enabled = False
                CboTipoDocumento.Enabled = False
                LblNatOperacao.Enabled = False
                mskNatOperacao.Enabled = False
                CboNaturezaOperacao.Enabled = False
                CmdLimpaNatOperacao.Enabled = False
                PanLoteFinanceiro.Enabled = False
                LblNLoteFinanceiro.Enabled = False
                LblSituacao.Enabled = False
                OptNormal.Enabled = False
                OptPendente.Enabled = False
    
                'APLICACAO DIRETA
                PanCrDestino.Enabled = False
                LblCrDestino.Enabled = False
                MskCrDestino.Enabled = False
                CboCrDestino.Enabled = False
        
                'VALORES
                FraValoresNota.Enabled = False
                subHabValores False
                LblVlMercadoria(0).Enabled = False
                LblValMercadoria(0).Enabled = False
                TDBGrid1.Enabled = False
                CmdInserirItem.Enabled = False
                CmdAlterarItem.Enabled = False
                cmdExcluirItem.Enabled = False
                TDBGrid2.Enabled = False
                CmdInserirCondPag.Enabled = False
                CmdAlterarCondPag.Enabled = False
                CmdExcluirCondPag.Enabled = False
                
                If Not IsNull(XLO_FINANCEIRO!nofi_cd_NotaGlosaDev) Then
                    CmdGravar.Enabled = False
                End If
            Else
                PanLoteFinanceiro.Enabled = True
                LblSituacao.Enabled = True
                OptNormal.Enabled = True
                OptPendente.Enabled = True
            End If
        Else
            PanLoteFinanceiro.Enabled = True
            LblSituacao.Enabled = True
            OptNormal.Enabled = True
            OptPendente.Enabled = True
        End If
        XLO_FINANCEIRO.Close
        Set XLO_FINANCEIRO = Nothing
    End If

'VALORES
    LblValMercadoria(0).Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_ValorMercadoria), 0)
    LblValMercadoria(1).Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_ValorMercadoria), 0)
    TxtVlDesconto.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_Desconto), 0)
    TxtVlFrete.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_Frete), 0)
    TxtVlSeguro.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_Seguro), 0)
    TxtVlOutrasDespesas.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_OutrasDespesas), 0)
    TxtVlBaseIcms.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_BaseIcms), 2)
    TxtVlIcms.Text = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_Icms), 2)
    LblValIpi.Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA!enma_vl_Ipi), 2)

'VERIFICA SE TEM OU NÃO TEM FRETE FOB
    If FunNulo(XLO_ENTRADA!enma_tx_FreteFob) = "S" Then
        ChkFrete.Value = 0
    Else
        ChkFrete.Value = 1
    End If

'ITENS
    XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
    VFX_ITENS.Clear
    TDBGrid1.Array = VFX_ITENS
    SubQOpenRecordset XLO_ALTERACAO, XGT_SQL, Estatico
    
    If XLO_ALTERACAO.RecordCount > 0 Then
        XLO_ALTERACAO.MoveFirst
        Do While Not XLO_ALTERACAO.EOF
            If VFX_ITENS(0, 0) = Empty Then
                XLL_INDICEGRID = 0
            Else
                VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                XLL_INDICEGRID = VFX_ITENS.UpperBound(1)
            End If
            
            XLT_CODMATERIAL = Format(XLO_ALTERACAO!mate_cd_Reduzido, "00000") & "-" _
                                   & XLO_ALTERACAO!mate_nr_Digito
            VFX_ITENS(XLL_INDICEGRID, 0) = XLT_CODMATERIAL
            VFX_ITENS(XLL_INDICEGRID, 1) = FunNulo(XLO_ALTERACAO!mate_tx_NomeGenerico.Value)
            VFX_ITENS(XLL_INDICEGRID, 2) = FunNulo(XLO_ALTERACAO!fabr_tx_fabricante.Value)
            VFX_ITENS(XLL_INDICEGRID, 3) = FunNulo(XLO_ALTERACAO!unfo_cd_UnidadeFornecimento.Value)
            VFX_ITENS(XLL_INDICEGRID, 4) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!iten_vl_QuantItem.Value), 0)
            VFX_ITENS(XLL_INDICEGRID, 5) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!iten_vl_Unitarioitem.Value), 0)
            VFX_ITENS(XLL_INDICEGRID, 7) = FunNuloVal(XLO_ALTERACAO!fabr_cd_Codigo.Value)
            VFX_ITENS(XLL_INDICEGRID, 8) = FunNulo(XLO_ALTERACAO!mate_cd_Estoque.Value)
            VFX_ITENS(XLL_INDICEGRID, 9) = FunNulo(XLO_ALTERACAO!mate_cd_Reduzido.Value)
            VFX_ITENS(XLL_INDICEGRID, 10) = ""
            
            If XFT_ESTOQUEENTRADA = 1 Then
                VFX_ITENS(XLL_INDICEGRID, 11) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!iten_vl_PercIPI.Value), 2)
            Else
                VFX_ITENS(XLL_INDICEGRID, 11) = FormatNumber(0, 2)
            End If
            
            VFX_ITENS(XLL_INDICEGRID, 12) = FunNuloVal(XLO_ALTERACAO!iten_cd_Codigo.Value)
            VFX_ITENS(XLL_INDICEGRID, 13) = FunNulo(XLO_ALTERACAO!cate_cd_categoria.Value)
            VFX_ITENS(XLL_INDICEGRID, 14) = FunNulo(XLO_ALTERACAO!iten_cd_NaturezaItem.Value)
            VFX_ITENS(XLL_INDICEGRID, 15) = FunNulo(XLO_ALTERACAO!iten_tx_ListaAF.Value)
            VFX_ITENS(XLL_INDICEGRID, 16) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!iten_vl_QuantItem.Value), 0)
            VFX_ITENS(XLL_INDICEGRID, 17) = FunNulo(XLO_ALTERACAO!unfo_cd_UnidadeFornecimento.Value)
            VFX_ITENS(XLL_INDICEGRID, 18) = FunNulo(XLO_ALTERACAO!iten_nr_Remessa.Value)
            
            If VFX_ITENS(XLL_INDICEGRID, 18) <> "" Then
                XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & VFX_ITENS(XLL_INDICEGRID, 18)
                SubQOpenRecordset XLO_NF, XGT_SQL, Estatico
                VFX_ITENS(XLL_INDICEGRID, 19) = FunNulo(XLO_NF!enma_nr_NotaFiscal.Value)
            End If
            
            XLF_VLIPI = VFX_ITENS(XLL_INDICEGRID, 4) * VFX_ITENS(XLL_INDICEGRID, 5) * (VFX_ITENS(XLL_INDICEGRID, 11) / 100)
            VFX_ITENS(XLL_INDICEGRID, 6) = XLF_VLIPI
            XLO_ALTERACAO.MoveNext
        Loop
        
        TDBGrid1.ReBind
    End If
    
    XLO_ALTERACAO.Close
    Set XLO_ALTERACAO = Nothing
    
    If XFT_ESTOQUEENTRADA = 7 Then
        CmdInserirItem.Enabled = False
    End If

    'CONDIÇÕES DE PAGAMENTO
    VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
    VFX_CONDPAGAMENTO.Clear
    TDBGrid2.Array = VFX_CONDPAGAMENTO
    XGT_SQL = "SELECT * FROM CondicoesPagamentoEntrada WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
    SubQOpenRecordset XLO_ALTERACAO, XGT_SQL, Estatico
    
    If XLO_ALTERACAO.RecordCount > 0 Then
        XLO_ALTERACAO.MoveFirst
        
        Do While Not XLO_ALTERACAO.EOF
            If VFX_CONDPAGAMENTO(0, 0) = Empty Then
                XLL_INDICEGRID = 0
            Else
                VFX_CONDPAGAMENTO.Insert 1, VFX_CONDPAGAMENTO.UpperBound(1) + 1
                XLL_INDICEGRID = VFX_CONDPAGAMENTO.UpperBound(1)
            End If
            
            VFX_CONDPAGAMENTO(XLL_INDICEGRID, 0) = FunNulo(XLO_ALTERACAO!cope_cd_Duplicata.Value)
            VFX_CONDPAGAMENTO(XLL_INDICEGRID, 4) = FunNulo(XLO_ALTERACAO!cope_tx_Unica.Value)
            
            If FunNulo(lblNotaFiscalFin.Caption) <> "" Then
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 5) = FunDuplicata(lblNotaFiscalFin, _
                                                       FunNulo(XLO_ALTERACAO!cope_cd_Duplicata.Value))
            End If
            
            If FunNulo(XLO_ALTERACAO!cope_tx_Unica.Value) <> "U" Then
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 1) = FunCodParcela(VFX_CONDPAGAMENTO(XLL_INDICEGRID, 0), VFX_CONDPAGAMENTO(XLL_INDICEGRID, 4))
            Else
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 1) = "Parcela Única"
                CmdInserirCondPag.Enabled = False
            End If
            
            VFX_CONDPAGAMENTO(XLL_INDICEGRID, 2) = FunNulo(XLO_ALTERACAO!cope_dt_Vencimento.Value)
            VFX_CONDPAGAMENTO(XLL_INDICEGRID, 3) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!cope_vl_ValorDuplicata.Value), 0)
            XLO_ALTERACAO.MoveNext
        Loop
    End If
    XLO_ALTERACAO.Close

    'FRETE FOB
    If ChkFrete.Value = 0 Then
        TabEntradaMateriais.TabEnabled(5) = True
        XGT_SQL = "SELECT * FROM FretesFob WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
        SubQOpenRecordset XLO_ALTERACAO, XGT_SQL, Estatico
        
        If XLO_ALTERACAO.RecordCount > 0 Then
            CboTipoDocFob.BoundText = FunNulo(XLO_ALTERACAO!tido_cd_tipodoc.Value)
            CboFornFob.BoundText = FunNulo(XLO_ALTERACAO!focl_cd_FornCli.Value)
            TxtNotaFob.Text = FunNulo(XLO_ALTERACAO!frfo_nr_NotaFiscal.Value)
            XFT_NOTAFOB = TxtNotaFob.Text
            TxtSerieFob.Text = FunNulo(XLO_ALTERACAO!frfo_nr_Serie.Value)
            XFT_SERIEFOB = TxtSerieFob.Text
            DtpEmissaoFob.Value = XLO_ALTERACAO!frfo_dt_Emissao.Value
            TxtVlFreteFob.Text = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!frfo_vl_Frete.Value), 0)
            XFF_VLFRETEFOB = CDbl(TxtVlFreteFob.Text)
            TxtVlBaseIcmsFob.Text = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!frfo_vl_BaseIcms.Value), 2)
            TxtPercIcmsFob.Text = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!frfo_vl_Icms.Value), 2)
            LblVlTotIcmsFob.Caption = CDbl(TxtVlBaseIcmsFob.Text) * CDbl(TxtPercIcmsFob.Text) / 100
            LblVlTotIcmsFob.Caption = FunFormtCasaDesc(LblVlTotIcmsFob.Caption, 2)
            LblNFiscalFobFin.Caption = FunNulo(XLO_ALTERACAO!nofi_cd_notafiscal)
            
            If FunNulo(XLO_ALTERACAO!frfo_tx_Situacao) = "N" Then
                OptNFreteFob.Value = True
            Else
                OptPFreteFob.Value = True
            End If
            
            If FunNulo(XLO_ALTERACAO!nofi_cd_notafiscal) <> "" Then
                ChkFrete.Enabled = False
                LblFrete.Enabled = False
            End If
        
        End If
        XLO_ALTERACAO.Close
        
        'CONDIÇÕES DE PAGAMENTO FRETE FOB
        XGT_SQL = "SELECT * FROM CondicoesPagamentoFOB WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
        VFX_CONDPAGFOB.ReDim 0, 0, 0, TDBGrid3.Columns.Count
        VFX_CONDPAGFOB.Clear
        TDBGrid3.Array = VFX_CONDPAGFOB
        SubQOpenRecordset XLO_ALTERACAO, XGT_SQL, Estatico
        
        If XLO_ALTERACAO.RecordCount > 0 Then
            XLO_ALTERACAO.MoveFirst
            Do While Not XLO_ALTERACAO.EOF
                If VFX_CONDPAGFOB(0, 0) = Empty Then
                    XLL_INDICEGRID = 0
                Else
                    VFX_CONDPAGFOB.Insert 1, VFX_CONDPAGFOB.UpperBound(1) + 1
                    XLL_INDICEGRID = VFX_CONDPAGFOB.UpperBound(1)
                End If
                
                VFX_CONDPAGFOB(XLL_INDICEGRID, 0) = FunNulo(XLO_ALTERACAO!cpfo_cd_Duplicata.Value)
                VFX_CONDPAGFOB(XLL_INDICEGRID, 4) = FunNulo(XLO_ALTERACAO!cpfo_tx_Unica.Value)
                
                If FunNulo(LblNFiscalFobFin.Caption) <> "" Then
                    VFX_CONDPAGFOB(XLL_INDICEGRID, 5) = FunDuplicata(LblNFiscalFobFin, _
                                                           FunNulo(XLO_ALTERACAO!cpfo_cd_Duplicata.Value))
                End If
                
                If FunNulo(XLO_ALTERACAO!cpfo_tx_Unica.Value) <> "U" Then
                    VFX_CONDPAGFOB(XLL_INDICEGRID, 1) = FunCodParcela(VFX_CONDPAGFOB(XLL_INDICEGRID, 0), VFX_CONDPAGFOB(XLL_INDICEGRID, 4))
                Else
                    VFX_CONDPAGFOB(XLL_INDICEGRID, 1) = "Parcela Única"
                    CmdInserirCondPagFob.Enabled = False
                End If
                
                VFX_CONDPAGFOB(XLL_INDICEGRID, 1) = FunCodParcela(VFX_CONDPAGFOB(XLL_INDICEGRID, 0), VFX_CONDPAGFOB(XLL_INDICEGRID, 4))
                VFX_CONDPAGFOB(XLL_INDICEGRID, 2) = FunNulo(XLO_ALTERACAO!cpfo_dt_Vencimento.Value)
                VFX_CONDPAGFOB(XLL_INDICEGRID, 3) = FunFormtCasaDesc(FunNuloVal(XLO_ALTERACAO!cpfo_vl_ValorDuplicata.Value), 0)
                
                If FunNulo(LblNFiscalFobFin.Caption) <> "" Then
                    VFX_CONDPAGFOB(XLL_INDICEGRID, 5) = FunDuplicata(LblNFiscalFobFin, _
                                                       FunNulo(XLO_ALTERACAO!cpfo_cd_Duplicata.Value))
                End If
                
                XLO_ALTERACAO.MoveNext
            Loop
        End If
        XLO_ALTERACAO.Close
    Else
        TxtVlFreteFob.Text = 0
    End If
    
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
    XFF_VLENTRADA = CDbl(LblVlTotalNotaFiscal.Caption)
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
'VARIAVEIS
    Dim XLO_FATURA      As ADODB.Recordset
    Dim XLF_QUANTFATURA As Double
    Dim XLL_FATURA      As Long
    Dim XLT_SQL             As String
'TRATAMENTO DE ERROR
   On Error GoTo TrataErro

'CHECA SE ESTA TUDO CORRETO
    Screen.MousePointer = vbHourglass
    If funChecarCampos Then
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    Conexao.BeginTrans

'GRAVA ENTRADA
    SubGravaEntrada

'GRAVA ITENS DA NOTA
    SubGravaItens VFX_ITENS, XFL_CODIGOENTRADA

'GRAVA CONDIÇÕES DA PAGAMENTO
    If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 7 Then
        If Not funGravaCondPagamento Then
            Conexao.RollbackTrans
            Unload Me
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
    End If

'GRAVA CONTABILIZAÇÃO DA NOTA
    If PCliente <> "APAE" Then '08/12/09
        If CboTipoDocumento.Text <> "NOTA CONTROLE ESTOQUE" Then
           subContabilidade
        Else
            If XInserir = "A" Then
                'LIMPA DISTRIBUIÇÃO
                 XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
                 Conexao.Execute XGT_SQL
                        
                 'LIMPA DUPLICATA
                 XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_nr_Fatura=" & XLL_FATURA
                 Conexao.Execute XGT_SQL
                        
                 'LIMPA NOTA
                 XGT_SQL = "DELETE FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
                 Conexao.Execute XGT_SQL
            
                'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
                XLT_SQL = "DELETE FROM Lancamentos " & _
                            "WHERE lanc_cd_Estoque = " & CStr(XFL_CODIGOENTRADA) & " AND " & _
                                  "lanc_tx_Origem = 'EE' AND " & _
                                  "empr_cd_empresa = " & CStr(PCodEmpresa)
                Conexao.Execute XLT_SQL
            End If
        End If
    End If
    
    'GRAVA FRETE FOB
    If XFT_ESTOQUEENTRADA = "1" Then
        If TabEntradaMateriais.TabEnabled(5) Then
            subGravaFreteFob
           If CboTipoDocumento.Text <> "NOTA CONTROLE ESTOQUE" Then
               subContabilidadeFRETE
           End If
        Else
            If FunNulo(LblNFiscalFobFin.Caption) = "" Then
                XGT_SQL = "DELETE FROM CondicoesPagamentoFob WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
                Conexao.Execute XGT_SQL
                XGT_SQL = "DELETE FROM fretesFob WHERE enma_nr_Ordem = " & Chave
                Conexao.Execute XGT_SQL
                XGT_SQL = "DELETE FROM Lancamentos " & _
                            "WHERE lanc_cd_Estoque = " & CStr(XFL_CODIGOENTRADA) & " AND " & _
                                  "lanc_tx_Origem = 'EF' AND " & _
                                  "empr_cd_empresa = " & CStr(PCodEmpresa)
                Conexao.Execute XGT_SQL
            End If
        End If
    End If

    'GRAVA FATURAS DE CONSIGNAÇÕES -
    If XFT_ESTOQUEENTRADA = 7 Then
        XGT_SQL = "SELECT * FROM Consignacoes"
        SubQOpenRecordset XLO_FATURA, XGT_SQL, Dinamico
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                XLO_FATURA.Filter = "cons_nr_Ordem=" & VFX_ITENS(XGI_INDICE, 15)
                If Not XLO_FATURA.EOF Then
                    If XLO_FATURA!cons_bl_Concluido <> "S" Then
                        XLF_QUANTFATURA = XLO_FATURA!cons_vl_QuantFaturado + _
                                     FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                                             VFX_ITENS(XGI_INDICE, 3), _
                                             VFX_ITENS(XGI_INDICE, 4))
                        'Se for alterar não deve acumular a quantidade anterior
                        If VFX_ITENS(XGI_INDICE, 16) <> "" And XInserir = "A" Then
                            XLF_QUANTFATURA = XLF_QUANTFATURA - _
                            FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 9), _
                                VFX_ITENS(XGI_INDICE, 17), _
                                VFX_ITENS(XGI_INDICE, 16))
                        End If
                        XLO_FATURA!cons_vl_QuantFaturado = XLF_QUANTFATURA
                        If XLO_FATURA!cons_vl_QuantEntrada = XLF_QUANTFATURA Then
                            XLO_FATURA!cons_bl_Concluido = "S"
                        End If
                    End If
                    XLO_FATURA.Update
                End If
            End If
        Next
        XLO_FATURA.Close
        Set XLO_FATURA = Nothing
    End If

    'GRAVA REMESSAS DE CONSIGNAÇÃO
    If XFT_ESTOQUEENTRADA = "3" Then
        SubGravaConsignacao XFL_CODIGOENTRADA, _
            FunNulo(datFornecedor.Recordset!focl_cd_FornCli)
    End If

    'ATUALIZA SALDO DO MATERIAL E CUSTO MEDIO
    If XInserir = "I" Then
        If DtpEntrega.Value >= XFD_ULTENTRADA Then 'SE DATA DE ENTREGA MAIOR OU IGUAL A ULTIMA DATA DE ENTRADA
            If XFT_ESTOQUEENTRADA <> "7" Then
            
'           SubInclusaoSalCMEntrada XLT_TIPONOTA,           O TIPO DA NOTA FISCAL NO CASO DE ENTRADA (1-ENTRADA NORMAL, 6-APL)
'                                   XLF_VLMERCADORIA,       VALOR DA MERCADORIA NA NOTA
'                                   XLB_CHFRETE,            TIPO DO FRETE = OPCAO DE FRETE NORMAL E FRETE FOB
'                                   XLF_VLFRETE,            VALOR DO FRETE NORMAL
'                                   XLF_VLFRETEFOB,         VALOR DO FRETE FOB
'                                   XLF_VLSEGURO,           VALOR DO SEGURO
'                                   XLF_VLOUTRASDESPESAS,   VALOR DE OUTRAS DEPESAS
'                                   XLF_VLDESCONTOS,        VALOR DE DESCONTOS
'                                   XLF_VLIPINOTA,          VALOR DO TOTAL DO IPI NA NOTA
'                                   VLX_ITENS,              ARRAY QUE ARMAZENA OS ITENS DA NOTA
'                                   XLT_ALMOXARIFADO,       CODIGO DO ALMOXARIFADO
'                                   XLD_DTMOVIMENTO         DATA DO MOVIMENTO
            
                SubInclusaoSalCMEntrada XFT_ESTOQUEENTRADA, _
                    LblValMercadoria(0).Caption, _
                    IIf(ChkFrete.Value = 1, True, False), _
                    TxtVlFrete.Text, TxtVlFreteFob.Text, TxtVlSeguro.Text, _
                    TxtVlOutrasDespesas.Text, TxtVlDesconto.Text, LblValIpi.Caption, _
                    VFX_ITENS, XFT_CODALMOXARIFADO, DtpEntrega.Value
            Else
                SubSaldoCMTotal VFX_ITENS, False, DtpEntrega.Value
            End If
        Else 'SE DATA DE ENTREGA ANTERIOR À ULTIMA DATA DE ENTRADA
            SubSaldoCMTotal VFX_ITENS, True, DtpEntrega.Value
        End If
    Else
        If XFD_DATENTRADA <> DtpEntrega.Value Or _
           CDbl(XFF_VLENTRADA) <> CDbl(LblVlTotalNotaFiscal.Caption) Or _
           CDbl(XFF_VLFRETEFOB) <> CDbl(TxtVlFreteFob.Text) Or _
           XFB_ITEM Then
            'Não deveria checar saldo negativo aqui ???
            SubSaldoCMTotal VFX_ITENS, False, DtpEntrega.Value
        End If
    End If

    'GRAVA APLICAÇÃO DIRETA
    If XFB_APLICACAODIRETA Then
        subGravaApl XFL_CODIGOENTRADA, VFX_ITENS, XFT_CODALMOXARIFADO, _
            DatCrDestino.Recordset!cere_cd_PCR, XInserir, DtpEntrega.Value
        'SubSaldoCMTotal VFX_ITENS
    End If

    'GRAVA AF´s
    If ChkNAf.Value = 1 Then
        subGravaAF XFL_CODIGOENTRADA, VFX_ITENS
    End If
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault

    'FINALIZA OPERAÇÃO E FECHA FORMULARIO
    Unload Formulario

    Exit Sub
    
    
TrataErro:
    Conexao.RollbackTrans
    
    funTrataErros (ComMensagem)
    
    Screen.MousePointer = vbDefault
    
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmEntradaMateriais
    Formulario.Top = 1000
    Formulario.Left = 0
    If XFT_ESTOQUEENTRADA = "1" Then
        TabEntradaMateriais.Tab = 0
        If Me.Visible Then
            If ChkNAf.Enabled Then
                ChkNAf.SetFocus
            Else
                If cboFornecedor(0).Enabled Then
                    cboFornecedor(0).SetFocus
                End If
            End If
        End If
        LblTotNF.Visible = True
        TxtTotNF.Visible = True
        If XInserir = "A" Then
            TxtTotNF.Text = LblVlTotalNotaFiscal.Caption
        End If
    Else
        TabEntradaMateriais.Tab = 1
        If Me.Visible Then
            If cboFornecedor(1).Enabled Then
                cboFornecedor(1).SetFocus
            End If
        End If
        LblTotNF.Visible = False
        TxtTotNF.Visible = False
    End If
End Sub

'Checagem de campos
Function funChecarCampos() As Boolean
'VARIAVEIS
    Dim XLO_NOTA            As ADODB.Recordset  'VERIFICA SE NOTA EXISTE
    Dim XLD_VlTotalItens    As Double           'TOTAL DO VL DOS ITEMS
    Dim XLD_VlTotalIpiItens As Double           'TOTAL DO VL DO IPI DOS ITENS
    Dim XLD_VALOR           As Double           'VALOR DA CONDIÇÃO DE PAGAMAENTO
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    funChecarCampos = True
    
'Dados da AF
    If ChkNAf.Value = 1 Then
        If LstAfSelecionadas.ListCount = 0 Then
            Screen.MousePointer = vbDefault
            MsgBox "É Obrigatorio Seleciona pelo menos uma AF", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If

    If FunObrigatorioCBO(cboFornecedor(0), "O Fornecedor é Obrigatório") Then Exit Function

'DADOS DA NOTA
    If DtpEntrega.Value < DtpEmissao.Value Then
        Screen.MousePointer = vbDefault
        MsgBox "Data da Entrega não pode ser Menor que Data da Emissão", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    If DtpEntrega.Value > Date Then
        Screen.MousePointer = vbDefault
        MsgBox "Data da Entrega não pode ser Maior que a Data Corrente", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    If FunObrigatorioCBO(CboNaturezaOperacao, "A Natureza da Operação é Obrigatória") Then Exit Function
    If FunObrigatorioMSK(mskNatOperacao, "A Natureza da Operação é Obrigatória") Then Exit Function
    If CboCrDestino.Enabled Then
        If FunObrigatorioMSK(MskCrDestino, "O Centro de Custo é Obrigatório") Then Exit Function
'        If DatCrDestino.Recordset.Fields("cere_cd_Pcr") = XFT_CODALMOXARIFADO Then
'            Screen.MousePointer = vbDefault
'            MsgBox "O Centro de Custo Destino não pode ser o Origem", vbCritical + vbOKOnly, "ATENÇÃO"
'            Exit Function
'        End If
    End If
    If XFT_ESTOQUEENTRADA = "1" Then
        If TxtTotNF.Text <> LblVlTotalNotaFiscal.Caption Then
            Screen.MousePointer = vbDefault
            MsgBox "O Total da NF não confere com o valor calculado a partir dos dados digitados.", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If
   
''CHECA SALDO DO MATERIAL para evitar falta de saldo no momento da gravação (segurança extrema)
'também garante a mudança da data, pois esta verificando lá, mas deixava gravar
    Call DtpEntrega_Change
    
    If XFT_NOTA <> TxtNNotaFiscal.Text Or XFT_SERIE <> TxtSerie.Text Then
        XGT_SQL = "SELECT COUNT(*) AS NOTAEXISTE FROM EntradaMateriais WHERE focl_cd_FornCli=" & _
                  datFornecedor.Recordset.Fields("focl_cd_FornCli") & " AND enma_nr_NotaFiscal='" & _
                  FunNulo(TxtNNotaFiscal.Text) & "' AND enma_nr_Serie = '" & _
                  FunNulo(TxtSerie.Text) & "'"
        SubQOpenRecordset XLO_NOTA, XGT_SQL, Estatico
        If XLO_NOTA!NOTAEXISTE > 0 Then
            Screen.MousePointer = vbDefault
            XLO_NOTA.Close
            Set XLO_NOTA = Nothing
            MsgBox "Nota Fiscal já Cadastrada", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
        XLO_NOTA.Close
        Set XLO_NOTA = Nothing

'verifica se esta nota ja existe no financeiro
        If XGB_PQUALIFIN Then
            XGT_SQL = "SELECT COUNT(*) AS NOTAEXISTE FROM notasfiscais WHERE focl_cd_FornCli=" & _
                      datFornecedor.Recordset.Fields("focl_cd_FornCli") & " AND nofi_nr_documento = '" & _
                      FunNulo(TxtNNotaFiscal.Text) & "' AND nofi_tx_serie = '" & _
                      FunNulo(TxtSerie.Text) & "'"
            SubQOpenRecordset XLO_NOTA, XGT_SQL, Estatico
            If XLO_NOTA!NOTAEXISTE > 0 Then
                Screen.MousePointer = vbDefault
                XLO_NOTA.Close
                Set XLO_NOTA = Nothing
                MsgBox "Nota Fiscal já Cadastrada no Sistema Financeiro", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
            XLO_NOTA.Close
            Set XLO_NOTA = Nothing
        End If
    End If

'VERIFICA SE EMPRESA JA POSSUI CONTA CORRENTE CADASTRADA
    If XGB_PQUALIFIN Then
        If FunNulo(FunContCorrEmpr()) = "" Then
            Screen.MousePointer = vbDefault
            MsgBox "A Empresa não possui Conta Corrente Cadastrada, favor Cadastrar", vbCritical, "ATENÇÃO"
            Exit Function
        End If
    End If

'verifica se existe cotação do indexador para a data
    If Not FunCotacao(CStr(DtpEntrega.Value)) Then
        Screen.MousePointer = vbDefault
        Exit Function
    End If

'Valores
    'If FunObrigatorioTXT(LblValMercadoria(0), "O Valor da Mercadoria é Obrigatório") Then Exit Function
    'If CDbl(LblValMercadoria(0).caption) = 0 Then
    '    Screen.MousePointer = vbDefault
    '    MsgBox "O Valor da Mercadoria tem de ser Maior que Zero", vbCritical + vbOKOnly, "ATENÇÃO"
    '    Exit Function
    'End If

'Itens
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 0) = Empty Then
            Screen.MousePointer = vbDefault
            MsgBox "É Obrigatório o cadastramento de pelo menos um Item", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        Else
            If VFX_ITENS(0, 10) = "E" Then
                Screen.MousePointer = vbDefault
                MsgBox "O Item cadastrado esta marcado para exclusão, Deve existir pelo menos um Item cadastrado", _
                    vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
    End If

'condições de pagamento
    If XFT_ESTOQUEENTRADA = "1" Or XFT_ESTOQUEENTRADA = "7" Then
        If VFX_CONDPAGAMENTO(0, 0) <> Empty Then

'VERIFICA VALOR
            If VFX_CONDPAGAMENTO(0, 4) <> "U" Then
                XLD_VALOR = 0
                For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                    XLD_VALOR = XLD_VALOR + VFX_CONDPAGAMENTO(XGI_INDICE, 3)
                Next
                If Round(CDbl(XLD_VALOR), 2) <> Round(CDbl(LblVlTotalNotaFiscal.Caption), 2) Then
                    Screen.MousePointer = vbDefault
                    MsgBox "A Soma de Parcelas das Condições de Pagamento é Diferente do Valor da Nota", vbCritical + vbOKOnly, "ATENÇÃO"
                    Exit Function
                End If
            Else
                If CDbl(Trim(VFX_CONDPAGAMENTO(0, 3))) <> CDbl(Trim(LblVlTotalNotaFiscal.Caption)) Then
                    Screen.MousePointer = vbDefault
                    MsgBox "A Soma de Parcelas das Condições de Pagamento é Diferente do Valor da Nota", vbCritical + vbOKOnly, "ATENÇÃO"
                    Exit Function
                End If

'VERIFICA DATA
                If DtpEmissao.Value > CDate(VFX_CONDPAGAMENTO(0, 2)) Then
                    Screen.MousePointer = vbDefault
                    MsgBox "Data de Vencimento Anterior a Data de Emissão", vbCritical + vbOKOnly, "ATENÇÃO"
                    Exit Function
                End If
            End If
        End If

'condiçoes de pagamento
'Deve permitir para possibilitar a entrada de NFs que irão gerar fatura
    'If XFT_ESTOQUEENTRADA = "1" Or XFT_ESTOQUEENTRADA = "7" Then
       If VFX_CONDPAGAMENTO(0, 0) = Empty Then
            Screen.MousePointer = vbDefault
            If MsgBox("Não foi informado as Condições de Pagamento, Deseja faze-lo agora ?", _
            vbInformation + vbYesNo, "COND. PAGAMENTO") = vbYes Then
                If TabEntradaMateriais.TabEnabled(4) Then
                    TabEntradaMateriais.Tab = 4
                End If
                Exit Function
            End If
            Screen.MousePointer = vbHourglass
        End If
    'End If
'Frete Fob
        If TabEntradaMateriais.TabEnabled(5) Then
            If FunObrigatorioTXT(TxtVlFreteFob, "O Valor de Frete Fob é Obrigatório") Then Exit Function
            If CDbl(TxtVlFreteFob.Text) = 0 Then
                Screen.MousePointer = vbDefault
                MsgBox "O Valor do Frete Fob tem de ser Maior que Zero", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
            If XFT_NOTAFOB <> TxtNotaFob.Text Or XFT_SERIEFOB <> TxtSerieFob.Text Then
                XGT_SQL = "SELECT COUNT(*) AS NOTAEXISTE FROM FretesFob WHERE focl_cd_FornCli=" & _
                          DatFornServico.Recordset.Fields("focl_cd_FornCli") & " AND frfo_nr_NotaFiscal='" & _
                          TxtNotaFob.Text & "' AND frfo_nr_Serie = '" & TxtSerieFob.Text & "'"
                SubQOpenRecordset XLO_NOTA, XGT_SQL, Estatico
                If XLO_NOTA!NOTAEXISTE > 0 Then
                    XLO_NOTA.Close
                    Set XLO_NOTA = Nothing
                    
                    Screen.MousePointer = vbDefault
                    MsgBox "Nota Fiscal de Frete FOB já Cadastrada", vbInformation + vbOKOnly, "ATENÇÃO"
                    Exit Function
                End If
                XLO_NOTA.Close
                Set XLO_NOTA = Nothing
            End If


'condições de pagamento FRETE FOB
            If VFX_CONDPAGFOB(0, 0) <> Empty Then
                If VFX_CONDPAGFOB(0, 4) <> "U" Then
                    XLD_VALOR = 0
                    For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                        XLD_VALOR = XLD_VALOR + VFX_CONDPAGFOB(XGI_INDICE, 3)
                    Next
                    If CDbl(Trim(XLD_VALOR)) <> CDbl(Trim(TxtVlFreteFob.Text)) Then
                        Screen.MousePointer = vbDefault
                        MsgBox "A Soma de Parcelas das Condições de Pagamento do Frete Fob é Menor que o Valor do Frete", vbCritical + vbOKOnly, "ATENÇÃO"
                        Exit Function
                    End If
                Else
                    If CDbl(Trim(VFX_CONDPAGFOB(0, 3))) <> CDbl(Trim(TxtVlFreteFob.Text)) Then
                        Screen.MousePointer = vbDefault
                        MsgBox "A Soma de Parcelas das Condições de Pagamento FOB é Diferente do Valor da Nota", vbCritical + vbOKOnly, "ATENÇÃO"
                        Exit Function
                    End If

'VERIFICA DATA
                    If DtpEmissaoFob.Value > VFX_CONDPAGFOB(0, 2) Then
                        Screen.MousePointer = vbDefault
                        MsgBox "Data de Vencimento Anterior a Data de Emissão do Frete Fob", vbCritical + vbOKOnly, "ATENÇÃO"
                        Exit Function
                    End If
                End If
            End If
        End If

'Verifica se Valor Total da Mercadoria e Ipi batem com Total dos Itens
        XLD_VlTotalItens = 0
        XLD_VlTotalIpiItens = 0
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                XLD_VlTotalItens = XLD_VlTotalItens + VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)
                XLD_VlTotalIpiItens = XLD_VlTotalIpiItens + VFX_ITENS(XGI_INDICE, 6)
            End If
        Next
        If Round(CDbl(Trim(XLD_VlTotalItens))) <> Round(CDbl(Trim(LblValMercadoria(0).Caption))) Then
            Screen.MousePointer = vbDefault
            MsgBox "O Valor da Mercadoria esta Diferente da Soma dos Valores dos Itens", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
        If Round(CDbl(Trim(XLD_VlTotalIpiItens))) <> Round(CDbl(Trim(LblValIpi.Caption))) Then
            MsgBox "O Valor Total de IPI esta Diferente da Soma dos Valores de IPI dos Itens", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If

        If TabEntradaMateriais.TabEnabled(5) Then
            If VFX_CONDPAGFOB(0, 0) = Empty Then
                Screen.MousePointer = vbDefault
                If MsgBox("Não foi informado as Condições de Pagamento do Frete FOB, Deseja faze-lo agora?", vbInformation + vbYesNo, "COND. PAGAMENTO") = vbYes Then
                    Exit Function
                End If
                Screen.MousePointer = vbHourglass
            End If
        End If
    End If

'CHECA SALDO DO MATERIAL
    Call DtpEntrega_Change
    If Not XFB_CHECASALDO Then
        Exit Function
    End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona("C") Then
            Exit Function
        End If
    End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO DE FRETE NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If XFT_ESTOQUEENTRADA = "1" Then
            If TabEntradaMateriais.TabEnabled(5) Then
                If Not funProvisionaFRETE("C") Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    funChecarCampos = False
End Function

Private Sub LblFrete_Click()
    If XFT_ESTOQUEENTRADA = 1 Then
        If ChkFrete.Value = 0 Then
            ChkFrete.Value = 1
        Else
            ChkFrete.Value = 0
        End If
    End If
End Sub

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

Private Sub MskCrDestino_GotFocus()
    subSelecionaMSK MskCrDestino
End Sub
Private Sub MskCrDestino_LostFocus()
    MskCrDestino.PromptInclude = False
    If Len(Trim(MskCrDestino.Text)) <> 0 Then
        MskCrDestino.Text = Format(MskCrDestino.Text, Replace(pPCRmascara, "9", "0"))
        MskCrDestino.PromptInclude = True
        CboCrDestino.BoundText = MskCrDestino.Text
        If CboCrDestino.Text = "" Then
            MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCrDestino.SetFocus
        End If
    Else
        CboCrDestino.Text = ""
    End If
    'MskCrDestino.PromptInclude = True
End Sub

Private Sub mskNatOperacao_GotFocus()
    subSelecionaMSK mskNatOperacao
End Sub

Private Sub mskNatOperacao_LostFocus()
    mskNatOperacao.PromptInclude = False
    If Len(Trim(mskNatOperacao.Text)) <> 0 Then
        mskNatOperacao.Text = Format(mskNatOperacao.Text, "000")
        mskNatOperacao.PromptInclude = True
        CboNaturezaOperacao.BoundText = Trim(mskNatOperacao.Text)
        If CboNaturezaOperacao.Text = "" Then
            MsgBox "Não existe item de Natureza da Operação com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    Else
        CboNaturezaOperacao.Text = ""
    End If
    mskNatOperacao.PromptInclude = True

End Sub




Private Sub TabEntradaMateriais_Click(PreviousTab As Integer)
    If TabEntradaMateriais.Visible Then
        Select Case TabEntradaMateriais.Tab
            Case 0 'dados af
                If TxtNumAf.Enabled Then
                    TxtNumAf.SetFocus
                Else
                    If cboFornecedor(0).Enabled Then
                        cboFornecedor(0).SetFocus
                    End If
                End If
            Case 1 'dados gerais
                If TxtNNotaFiscal.Enabled Then
                    TxtNNotaFiscal.SetFocus
                End If
            Case 2  'valores
                If ChkFrete.Enabled Then
                    ChkFrete.SetFocus
                End If
            Case 3  'itens
                If TDBGrid1.Enabled Then
                    TDBGrid1.SetFocus
                End If
            Case 4  'Pagamentos
                If TDBGrid2.Enabled Then
                    TDBGrid2.SetFocus
                End If
            Case 5
                CboTipoDocFob.SetFocus
        End Select
    End If
End Sub






Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub


Private Sub TDBGrid1_GotFocus()
    If TabEntradaMateriais.TabEnabled(3) Then
        TabEntradaMateriais.Tab = 3
    End If
End Sub


Private Sub TDBGrid2_GotFocus()
    If TabEntradaMateriais.TabEnabled(4) Then
        TabEntradaMateriais.Tab = 4
    End If
End Sub


Private Sub TDBGrid3_GotFocus()
    If TabEntradaMateriais.TabEnabled(5) Then
        TabEntradaMateriais.Tab = 5
    End If
End Sub


Private Sub TxtNNotaFiscal_GotFocus()
    If TabEntradaMateriais.TabEnabled(1) Then
        TabEntradaMateriais.Tab = 1
        subSelecionaTXT TxtNNotaFiscal
    End If
End Sub

Private Sub TxtNNotaFiscal_LostFocus()
    Dim XLO_CHECAGEM     As ADODB.Recordset
    If TxtNNotaFiscal.Text <> "" And TxtNNotaFiscal.Text <> XFT_NOTAANT Then
        'Checagem na tabela do sistema de Materiais
        SubQOpenRecordset XLO_CHECAGEM, "SELECT * FROM EntradaMateriais WHERE focl_cd_forncli = " & cboFornecedor(0).BoundText & " and enma_nr_NotaFiscal = '" & TxtNNotaFiscal.Text & "'", Estatico
        If Not XLO_CHECAGEM.EOF Then
           MsgBox "Documento já cadastrado no Sistema de Materiais.", vbCritical + vbOKOnly, "ATENÇÃO"
           TxtNNotaFiscal.SetFocus
           XLO_CHECAGEM.Close
           Set XLO_CHECAGEM = Nothing
           Exit Sub
        End If
        XLO_CHECAGEM.Close
        'Checagem na tabela do sistema Financeiro
        SubQOpenRecordset XLO_CHECAGEM, "SELECT * FROM NotasFiscais WHERE focl_cd_forncli = " & cboFornecedor(0).BoundText & " and nofi_nr_documento = '" & TxtNNotaFiscal.Text & "'", Estatico
        If Not XLO_CHECAGEM.EOF Then
           MsgBox "Documento já cadastrado no Financeiro.", vbCritical + vbOKOnly, "ATENÇÃO"
           TxtNNotaFiscal.SetFocus
        End If
        XLO_CHECAGEM.Close
        Set XLO_CHECAGEM = Nothing
    End If
    
End Sub


Private Sub TxtNotaFob_GotFocus()
    subSelecionaTXT TxtNotaFob
End Sub


Private Sub TxtNumAf_GotFocus()
    TabEntradaMateriais.Tab = 0
    subSelecionaTXT TxtNumAf
End Sub
Private Sub TxtNumAf_LostFocus()
    Dim XLT_MSG As String
    Dim XLO_AF As ADODB.Recordset
    Dim XLB_ExisteAF As Boolean
    XLT_MSG = ""
    If Len(Trim(TxtNumAf.Text)) > 0 Then
        If IsNumeric(TxtNumAf.Text) Then
            'verifica aqui
            XGT_SQL = "SELECT COUNT(*) AS ExisteAf FROM AutorizacoesFornecimentos aufo " & _
                      "INNER JOIN centroresultados cere ON cere.cere_cd_pcr = aufo.cere_cd_pcr " & _
                      "WHERE aufo.aufo_cd_codigo = " & TxtNumAf.Text & " AND " & _
                      "cere.empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                      "aufo.aufo_dt_Fechamento IS NULL "
            SubQOpenRecordset XLO_AF, XGT_SQL, Estatico
            If XLO_AF.Fields("ExisteAF").Value = 0 Then
                XLT_MSG = "Autorização de Fornecimento não Cadastrada ou Concluída"
            Else
                XLO_AF.Close
                XGT_SQL = "SELECT focl_cd_FornCli FROM AutorizacoesFornecimentos " & _
                          "WHERE aufo_cd_codigo = " & TxtNumAf.Text & " AND " & _
                          "aufo_dt_Fechamento IS NULL GROUP BY focl_cd_FornCli"
                SubQOpenRecordset XLO_AF, XGT_SQL, Estatico
                cboFornecedor(0).BoundText = XLO_AF.Fields("focl_cd_FornCli")
                XLB_ExisteAF = True
                For XGI_INDICE = 0 To LstAfSelecionadas.ListCount - 1
                    LstAfSelecionadas.ListIndex = XGI_INDICE
                    If TxtNumAf.Text = LstAfSelecionadas.Text Then
                        XLB_ExisteAF = False
                        Exit For
                    End If
                Next
                If XLB_ExisteAF Then
                    LstAfSelecionadas.AddItem TxtNumAf.Text
                End If
                SubAlimentaAF
                subAlimentaItensAF
                subAlimentaCondPagAf
            End If
            XLO_AF.Close
        End If
        TxtNumAf.Text = ""
        Set XLO_AF = Nothing
    End If
    If XLT_MSG <> "" Then
        MsgBox XLT_MSG, vbInformation + vbOKOnly, "ANTEÇÃO"
        TxtNumAf.SetFocus
    End If
End Sub

Private Sub TxtPercIcmsFob_GotFocus()
    subSelecionaTXT TxtPercIcmsFob
End Sub


Private Sub TxtPercIcmsFob_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtPercIcmsFob.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtPercIcmsFob.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtPercIcmsFob.Text = FunFormtCasaDesc(TxtPercIcmsFob.Text, 2)
        LblVlTotIcmsFob.Caption = CDbl(TxtVlBaseIcmsFob.Text) * CDbl(TxtPercIcmsFob.Text) / 100
        LblVlTotIcmsFob.Caption = FunFormtCasaDesc(LblVlTotIcmsFob.Caption, 2)
        'subAtualizaTotal
    Else
        MsgBox "O Valor do Percentual ICMS  tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtPercIcmsFob.Text = FunFormtCasaDesc("0", 0)
        TxtPercIcmsFob.SetFocus
    End If
End Sub


Private Sub TxtPercIPIitem_GotFocus()
    subSelecionaTXT TxtPercIPIitem
End Sub


Private Sub TxtPercIPIitem_LostFocus()
    If IsNumeric(TxtPercIPIitem.Text) Then
        If CDbl(TxtPercIPIitem.Text) <> 0 Then
            TxtVlIpiItem.Text = ((CDbl(TxtPercIPIitem.Text) / 100) * (CDbl(TxtVlUnitarioItem) * CDbl(TxtVlQuantidadeItem.Text)))
        
            XFF_IPI = CDbl(TxtPercIPIitem.Text)
        Else
            TxtVlIpiItem.Text = 0
        End If
    Else
        MsgBox "O Percentual do Ipi tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtPercIPIitem.Text = 0
        TxtVlIpiItem.Text = 0
    End If
End Sub


Private Sub TxtSerie_LostFocus()
    TxtSerie.Text = UCase(TxtSerie.Text)
End Sub


Private Sub TxtSerieFob_GotFocus()
    subSelecionaTXT TxtSerieFob
End Sub


Private Sub TxtSerieFob_LostFocus()
        TxtSerieFob.Text = UCase(TxtSerieFob.Text)
End Sub


Private Sub TxtVlBaseIcms_GotFocus()
    subSelecionaTXT TxtVlBaseIcms
End Sub
Private Sub TxtVlBaseIcms_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlBaseIcms.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlBaseIcms.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlBaseIcms.Text = FunFormtCasaDesc(TxtVlBaseIcms.Text, 2)
        subAtualizaTotal
    Else
        MsgBox "O Valor da Base de ICMS tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlBaseIcms.Text = FunFormtCasaDesc("0", 2)
        TxtVlBaseIcms.SetFocus
    End If
End Sub

Private Sub TxtVlBaseIcmsFob_GotFocus()
    subSelecionaTXT TxtVlBaseIcmsFob
End Sub


Private Sub TxtVlBaseIcmsFob_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlBaseIcmsFob.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlBaseIcmsFob.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlBaseIcmsFob.Text = FunFormtCasaDesc(TxtVlBaseIcmsFob.Text, 2)
        LblVlTotIcmsFob.Caption = CDbl(TxtVlBaseIcmsFob.Text) * CDbl(TxtPercIcmsFob.Text) / 100
        'subAtualizaTotal
    Else
        MsgBox "O Valor da Base ICMS  tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlBaseIcmsFob.Text = FunFormtCasaDesc("0", 2)
        TxtVlBaseIcmsFob.SetFocus
    End If
End Sub


Private Sub TxtVlDesconto_GotFocus()
    subSelecionaTXT TxtVlDesconto
End Sub
Private Sub TxtVlDesconto_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlDesconto.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlDesconto.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlDesconto.Text = FunFormtCasaDesc(TxtVlDesconto.Text, 0)
        subAtualizaTotal
    Else
        MsgBox "O Valor do Desconto tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlDesconto.Text = FunFormtCasaDesc("0", 0)
        TxtVlDesconto.SetFocus
    End If
End Sub
Private Sub TxtVlFrete_GotFocus()
    subSelecionaTXT TxtVlFrete
End Sub
Private Sub TxtVlFrete_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlFrete.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlFrete.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlFrete.Text = FunFormtCasaDesc(TxtVlFrete.Text, 0)
        subAtualizaTotal
    Else
        MsgBox "O Valor do Frete tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlFrete.Text = FunFormtCasaDesc("0", 0)
        TxtVlFrete.SetFocus
    End If
End Sub

Private Sub TxtVlFreteFob_GotFocus()
    subSelecionaTXT TxtVlFreteFob
End Sub


Private Sub TxtVlFreteFob_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlFreteFob.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlFreteFob.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlFreteFob.Text = FunFormtCasaDesc(TxtVlFreteFob.Text, 0)
        'subAtualizaTotal
    Else
        MsgBox "O Valor do Frete Fob tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlFreteFob.Text = FunFormtCasaDesc("0", 0)
        TxtVlFreteFob.SetFocus
    End If
End Sub


Private Sub TxtVlIcms_GotFocus()
    subSelecionaTXT TxtVlIcms
End Sub
Private Sub TxtVlIcms_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlIcms.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlIcms.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlIcms.Text = FunFormtCasaDesc(TxtVlIcms.Text, 2)
        subAtualizaTotal
    Else
        MsgBox "O Valor do ICMS tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlIcms.Text = FunFormtCasaDesc("0", 2)
        TxtVlIcms.SetFocus
    End If
End Sub

Private Sub TxtVlIpiItem_Change()
    If IsNumeric(TxtVlIpiItem.Text) Then
        If CDbl(TxtVlIpiItem.Text) <> 0 Then
            TxtPercIPIitem.Text = (CDbl(TxtVlIpiItem.Text) / (CDbl(TxtVlUnitarioItem) * CDbl(TxtVlQuantidadeItem.Text))) * 100
        Else
            TxtPercIPIitem.Text = 0
        End If
    Else
        MsgBox "O Valor do Ipi tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlIpiItem.Text = 0
    End If
End Sub

Private Sub TxtVlIpiItem_GotFocus()
    subSelecionaTXT TxtVlIpiItem
End Sub

Private Sub TxtVlIpiItem_LostFocus()
    If Not IsNumeric(TxtVlIpiItem.Text) Then
        MsgBox "O Valor do Ipi tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlIpiItem.Text = 0
        TxtVlIpiItem.Text = FunFormtCasaDesc(TxtVlIpiItem.Text, 2)
    Else
        If (CDbl(Trim(TxtVlUnitarioItem.Text)) * _
            CDbl(Trim(TxtVlQuantidadeItem.Text)) * _
            XFF_IPI / 100) = CDbl(Trim(TxtVlIpiItem.Text)) Then
        Else
            If TxtVlIpiItem.Text = 0 Then
                XFF_IPI = 0
            Else
                XFF_IPI = CDbl(Trim(TxtVlIpiItem.Text)) / (CDbl(Trim(TxtVlUnitarioItem.Text)) * CDbl(Trim(TxtVlQuantidadeItem.Text))) * 100
            End If
        End If
    End If
End Sub


'ATUALIZA VALORES DE MECADORIA
Private Sub subAtualizaTotal()
'VARIAVEIS
    Dim XLO_VlTotal As Double
    
    If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 7 Then
        XLO_VlTotal = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlFrete.Text) + _
                       CDbl(TxtVlOutrasDespesas.Text) + CDbl(TxtVlSeguro.Text) + _
                       CDbl(LblValIpi.Caption)) - CDbl(TxtVlDesconto.Text)
        LblVlTotalNotaFiscal.Caption = XLO_VlTotal
        LblVlTotalNotaFiscal.Caption = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 2)
        TxtVlBaseIcms.Text = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 2)
        LblVlTotalIcms.Caption = CDbl(TxtVlBaseIcms.Text) * CDbl(TxtVlIcms.Text) / 100
        LblVlTotalIcms.Caption = FunFormtCasaDesc(LblVlTotalIcms.Caption, 2)
        LblValMercadoria(1).Caption = LblValMercadoria(0).Caption
        If DatTipoDocumento.Recordset.Fields("tido_tx_duplicata") = 1 Then
            If VFX_CONDPAGAMENTO(0, 0) = Empty Then
                subInsereRegistroVetor Array("U", "Parcela Única", _
                                     DtpEntrega.Value, LblVlTotalNotaFiscal.Caption, _
                                     "U", ""), _
                VFX_CONDPAGAMENTO, TDBGrid2
            Else
                VFX_CONDPAGAMENTO(0, 3) = LblVlTotalNotaFiscal.Caption
                TDBGrid2.ReBind
            End If
        End If
    Else
        LblVlTotalNotaFiscal.Caption = CDbl(LblValMercadoria(1).Caption)
        LblVlTotalNotaFiscal.Caption = FunFormtCasaDesc(LblVlTotalNotaFiscal.Caption, 2)
    End If
End Sub
Private Sub TxtVlOutrasDespesas_GotFocus()
    subSelecionaTXT TxtVlOutrasDespesas
End Sub
Private Sub TxtVlOutrasDespesas_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlOutrasDespesas.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlOutrasDespesas.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
        TxtVlOutrasDespesas.Text = FunFormtCasaDesc(TxtVlOutrasDespesas.Text, 0)
        subAtualizaTotal
    Else
        MsgBox "O Valor das Outras Despesas tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlOutrasDespesas.Text = FunFormtCasaDesc("0", 0)
        TxtVlOutrasDespesas.SetFocus
    End If
End Sub
Private Sub TxtVlParcela_GotFocus()
    subSelecionaTXT TxtVlParcela
End Sub

Private Sub TxtVlParcela_LostFocus()
    If Not IsNumeric(TxtVlParcela.Text) Then
        MsgBox "O Valor da Parcela tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlParcela.Text = FunFormtCasaDesc("0", 0)
    Else
        TxtVlParcela.Text = FunFormtCasaDesc(TxtVlParcela.Text, 0)
    End If
End Sub


Private Sub TxtVlParcFob_GotFocus()
    subSelecionaTXT TxtVlParcFob
End Sub


Private Sub TxtVlParcFob_LostFocus()
    If Not IsNumeric(TxtVlParcFob.Text) Then
        MsgBox "O Valor da Parcela tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlParcFob.Text = FunFormtCasaDesc("0", 0)
    Else
        TxtVlParcFob.Text = FunFormtCasaDesc(TxtVlParcFob.Text, 0)
    End If
End Sub


Private Sub TxtVlQuantidadeItem_GotFocus()
    subSelecionaTXT TxtVlQuantidadeItem
End Sub

Private Sub TxtVlQuantidadeItem_LostFocus()
    If IsNumeric(TxtVlQuantidadeItem.Text) Then
        If XFT_ESTOQUEENTRADA = 1 Then
            TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TxtVlQuantidadeItem.Text, 0)
            TxtVlIpiItem.Text = CDbl(Trim(TxtVlUnitarioItem.Text)) * _
                                CDbl(Trim(TxtVlQuantidadeItem.Text)) * _
                                XFF_IPI / 100
            TxtVlIpiItem.Text = FunFormtCasaDesc(TxtVlIpiItem.Text, 2)
        Else
            TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TxtVlQuantidadeItem.Text, 0)
        End If
    Else
        MsgBox "O Valor da Quantidade tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc("0", 0)
    End If
End Sub


Private Sub TxtVlSeguro_GotFocus()
    subSelecionaTXT TxtVlSeguro
End Sub
Private Sub TxtVlSeguro_LostFocus()
    XFB_NUMERO = True
    If (Len(Trim(TxtVlSeguro.Text)) <= 0) Then
        XFB_NUMERO = False
    End If
    If Not IsNumeric(TxtVlSeguro.Text) Then
        XFB_NUMERO = False
    End If
    If XFB_NUMERO Then
         TxtVlSeguro.Text = FunFormtCasaDesc(TxtVlSeguro.Text, 0)
        subAtualizaTotal
    Else
        MsgBox "O Valor do Seguro tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlSeguro.Text = 0
        TxtVlSeguro.SetFocus
    End If
End Sub
Private Sub Txttotnf_GotFocus()
    subSelecionaTXT TxtTotNF
End Sub
Private Sub TxtVlUnitarioItem_GotFocus()
    subSelecionaTXT TxtVlUnitarioItem
End Sub
'ALIMENTA LISTA DE AF´S
Public Sub subAlimentaListaAF(XLI_Fornecedor As Integer)
'variaveis
    Dim XLT_NAF As String
    Dim XLB_NAF As Boolean
    
    'limpa lista
    LstAF.Clear
    
    If XLI_Fornecedor > 0 Then
        'Elane - Alterado 01/12/05
        'O SQL foi modificado porque é necessário compara o total recibido desta AF. Estes valores podem estar distribuidos por várias notas.
        'Da forma que estava a rotina retornava sempre a situação da AF após o 1º pedido, sem fazer a dedução acumulada.
        'Larissa - Alterado 08/01/09
        XGT_SQL = "SELECT sum(reaf_vl_quantidade)AS TotalRecebido, aufo_cd_codigo, SaldoReceber " & _
                    " FROM ConsESTItensAF WHERE focl_cd_FornCli = " & XLI_Fornecedor & " AND empr_cd_empresa = " & PCodEmpresa & _
                    " GROUP BY aufo_cd_codigo, SaldoReceber " & _
                    " HAVING SaldoReceber > 0 " '25/03/09 - Patrícia. Inclusão do campo empr_cd_empresa na clausula WHERE.

    Else
        XGT_SQL = "SELECT * FROM ConsESTItensAF"
    End If
    
    subConectarControleDadosNV DatAutFornecimento, XGT_SQL, Estatico
    
    If DatAutFornecimento.Recordset.RecordCount > 0 Then
        DatAutFornecimento.Recordset.MoveFirst
        Do While Not DatAutFornecimento.Recordset.EOF
            XLT_NAF = DatAutFornecimento.Recordset.Fields("aufo_cd_codigo").Value
            XLB_NAF = False
            'PESQUISA REPSTIÇÃO DE AF´S
            For XGI_INDICE = 0 To LstAF.ListCount - 1
                LstAF.ListIndex = XGI_INDICE
                If XLT_NAF = LstAF.Text Then
                    XLB_NAF = True
                    Exit For
                End If
            Next
            If Not XLB_NAF Then
                LstAF.AddItem XLT_NAF
            End If
            DatAutFornecimento.Recordset.MoveNext
        Loop
        FraAF.Enabled = True
        FraAFSelecionadas.Enabled = True
        CmdInclui.Picture = ImgIcones.ListImages(1).Picture
        CmdExclui.Picture = ImgIcones.ListImages(3).Picture
        CmdIncluiTodos.Picture = ImgIcones.ListImages(5).Picture
        CmdExcluiTodos.Picture = ImgIcones.ListImages(7).Picture
        CmdInclui.Enabled = True
        CmdIncluiTodos.Enabled = True
        CmdExclui.Enabled = True
        CmdExcluiTodos.Enabled = True
    Else
        FraAF.Enabled = False
        FraAFSelecionadas.Enabled = False
        CmdInclui.Picture = ImgIcones.ListImages(2).Picture
        CmdExclui.Picture = ImgIcones.ListImages(4).Picture
        CmdIncluiTodos.Picture = ImgIcones.ListImages(6).Picture
        CmdExcluiTodos.Picture = ImgIcones.ListImages(8).Picture
        CmdInclui.Enabled = False
        CmdIncluiTodos.Enabled = False
        CmdExclui.Enabled = False
        CmdExcluiTodos.Enabled = False
    End If
End Sub
'ALIMENTA LISTA DE ITENS DE AF.
Public Sub subAlimentaItensAF()
'VARIAVEIS
    Dim XLT_LISTAAF         As String           'Lista de AF selecionadas
    Dim XLL_INDICEGRID      As Long             'Indice de Busca do Vetor e Grid
    Dim XLO_ITENSAF         As ADODB.Recordset  'Objeto de banco de dados
    Dim XLT_CODMATERIAL     As String           'Cod Material
    Dim XLT_CODFABRICANTE   As String           'Cod Fabricante
    Dim XLT_CODUNITEM       As String           'CODIGO DA UNIDADE
    Dim XLF_VALORITEM       As Double           'VALOR UNITARIO DO ITEM NA AF
    Dim XLB_ItensAF         As Boolean          'Verifica se Item ja esta cadastrado
    Dim XLF_VLMERCADORIA    As Double           'Valor da Mercadoria Calculado
    Dim XLF_VLIPI           As Double           'Valor do Ipi Calculado
    
    Screen.MousePointer = vbHourglass

'SO EFETUA PROCESSO SE OPÇÃO DE AF ESTIVER ATIVA
    If ChkNAf.Value = 1 Then
        '1º Passo - Seleciona a AF
        For XGI_INDICE = 0 To LstAfSelecionadas.ListCount - 1
            LstAfSelecionadas.ListIndex = XGI_INDICE
            XLT_LISTAAF = XLT_LISTAAF & LstAfSelecionadas.Text
            If XGI_INDICE < (LstAfSelecionadas.ListCount - 1) Then
                XLT_LISTAAF = XLT_LISTAAF & ", "
            End If
        Next
        
        '2º Passo - Montar query para seleção dos itens
        'Larissa 06/01/09 - Alteração da consulta dos itens da AF selecionada
        XGT_SQL = _
            "SELECT" & _
                " aufo_cd_Codigo, aufo_dt_Fechamento, focl_cd_FornCli," & _
                " mate_cd_Reduzido, mate_nr_Digito, mate_tx_NomeGenerico," & _
                " mate_cd_Estoque, cate_cd_Categoria, fabr_cd_Codigo," & _
                " fabr_tx_Fabricante, pedi_cd_Pedido, soli_cd_codigo," & _
                " unfo_cd_UnidadeFornecimento, itaf_vl_Valor, itaf_nr_PercIpi," & _
                " itaf_vl_Quantidade, SUM(reaf_vl_Quantidade) AS reaf_vl_Quantidade," & _
                " empr_cd_empresa, MIN(SaldoReceber) AS SaldoReceber" & _
            " FROM ConsESTItensAf" & _
            " WHERE aufo_cd_codigo in (" & XLT_LISTAAF & ") AND SaldoReceber <> 0 AND empr_cd_empresa = " & PCodEmpresa & _
            " GROUP BY aufo_cd_Codigo, aufo_dt_Fechamento, focl_cd_FornCli, mate_cd_Reduzido," & _
                " mate_nr_Digito, mate_tx_NomeGenerico, mate_cd_Estoque, cate_cd_Categoria," & _
                " fabr_cd_Codigo, fabr_tx_Fabricante, pedi_cd_Pedido, soli_cd_codigo," & _
                " unfo_cd_UnidadeFornecimento , itaf_vl_Valor, itaf_nr_PercIpi, itaf_vl_Quantidade, empr_cd_empresa" & _
            " ORDER BY aufo_cd_Codigo, mate_cd_Reduzido, Fabr_cd_Codigo"
        
        '3º Passo - Abre query
        SubQOpenRecordset XLO_ITENSAF, XGT_SQL, Estatico
        
        '4º Passo - Alimentar grid
        If XLO_ITENSAF.RecordCount > 0 Then
            VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count
            VFX_ITENS.Clear
            XLO_ITENSAF.MoveFirst
            Do While Not XLO_ITENSAF.EOF
                '5º Passo - Verifica se material ja estão cadastrados, _
                            COMPARA MATERIAL, FABRICANTE, UNIDADE E VALOR
                XLT_CODMATERIAL = Format(XLO_ITENSAF!mate_cd_Reduzido, "00000") & "-" _
                                       & XLO_ITENSAF!mate_nr_Digito
                XLT_CODFABRICANTE = FunNuloVal(XLO_ITENSAF!fabr_cd_Codigo)
                XLT_CODUNITEM = FunNulo(XLO_ITENSAF!unfo_cd_UnidadeFornecimento)
                XLF_VALORITEM = FunNuloVal(XLO_ITENSAF!itaf_vl_Valor)
                XLB_ItensAF = False
                
                If VFX_ITENS(0, 0) <> Empty Then
                    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                        If VFX_ITENS(XGI_INDICE, 0) = XLT_CODMATERIAL And _
                           VFX_ITENS(XGI_INDICE, 7) = XLT_CODFABRICANTE And _
                           VFX_ITENS(XGI_INDICE, 3) = XLT_CODUNITEM And _
                           VFX_ITENS(XGI_INDICE, 5) = XLF_VALORITEM Then
                            XLB_ItensAF = True
                            XLL_INDICEGRID = XGI_INDICE
                            Exit For
                        End If
                    Next
                End If
                
                '6º Passo - Inclusão ou alteração dos itens cadastrados
                If Not XLB_ItensAF Then
                    If VFX_ITENS(0, 0) = Empty Then
                        XLL_INDICEGRID = 0
                    Else
                        VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                        XLL_INDICEGRID = VFX_ITENS.UpperBound(1)
                    End If
                    
                    VFX_ITENS(XLL_INDICEGRID, 0) = XLT_CODMATERIAL
                    VFX_ITENS(XLL_INDICEGRID, 1) = FunNulo(XLO_ITENSAF!mate_tx_NomeGenerico)
                    VFX_ITENS(XLL_INDICEGRID, 2) = FunNulo(XLO_ITENSAF!fabr_tx_fabricante)
                    VFX_ITENS(XLL_INDICEGRID, 3) = FunNulo(XLO_ITENSAF!unfo_cd_UnidadeFornecimento)
                    'Elane - Alterado 01/12/05
                    VFX_ITENS(XLL_INDICEGRID, 4) = FunConverteUnForn(FunNulo(XLO_ITENSAF!mate_cd_Reduzido), _
                                                                     FunNuloVal(XLO_ITENSAF!SaldoReceber), _
                                                                     FunUnForn(FunNulo(XLO_ITENSAF!mate_cd_Reduzido)), _
                                                                     FunNulo(XLO_ITENSAF!unfo_cd_UnidadeFornecimento))
                    VFX_ITENS(XLL_INDICEGRID, 5) = FunFormtCasaDesc(FunNulo(XLO_ITENSAF!itaf_vl_Valor), 3)
                    VFX_ITENS(XLL_INDICEGRID, 7) = FunNuloVal(XLO_ITENSAF!fabr_cd_Codigo)
                    VFX_ITENS(XLL_INDICEGRID, 8) = FunNulo(XLO_ITENSAF!mate_cd_Estoque)
                    VFX_ITENS(XLL_INDICEGRID, 9) = FunNuloVal(XLO_ITENSAF!mate_cd_Reduzido)
                    VFX_ITENS(XLL_INDICEGRID, 11) = FunNuloVal(XLO_ITENSAF!itaf_nr_PercIpi)
                    VFX_ITENS(XLL_INDICEGRID, 13) = FunNulo(XLO_ITENSAF!cate_cd_categoria)
                    
                    Select Case XFT_ESTOQUEENTRADA
                        Case 1
                            VFX_ITENS(XLL_INDICEGRID, 14) = "N"
                        Case 2
                            VFX_ITENS(XLL_INDICEGRID, 14) = "D"
                        Case 3
                            VFX_ITENS(XLL_INDICEGRID, 14) = "C"
                    End Select
                    
                    VFX_ITENS(XLL_INDICEGRID, 6) = (VFX_ITENS(XLL_INDICEGRID, 4) * _
                                                    VFX_ITENS(XLL_INDICEGRID, 5) * _
                                                   (VFX_ITENS(XLL_INDICEGRID, 11) / 100))
                    VFX_ITENS(XLL_INDICEGRID, 15) = FunNulo(XLO_ITENSAF!aufo_cd_Codigo)
                Else
                    VFX_ITENS(XLL_INDICEGRID, 4) = VFX_ITENS(XLL_INDICEGRID, 4) + (FunConverteUnForn(FunNulo(XLO_ITENSAF!mate_cd_Reduzido), FunNuloVal(XLO_ITENSAF!SaldoReceber), FunUnForn(FunNulo(XLO_ITENSAF!mate_cd_Reduzido)), FunNulo(XLO_ITENSAF!unfo_cd_UnidadeFornecimento)))
                    VFX_ITENS(XLL_INDICEGRID, 11) = CDbl(FunNuloVal(XLO_ITENSAF!itaf_nr_PercIpi))
                    VFX_ITENS(XLL_INDICEGRID, 5) = CDbl(FunFormtCasaDesc(FunNulo(XLO_ITENSAF!itaf_vl_Valor), 3))
                    VFX_ITENS(XLL_INDICEGRID, 6) = (VFX_ITENS(XLL_INDICEGRID, 4) * _
                                                    VFX_ITENS(XLL_INDICEGRID, 5) * _
                                                   (VFX_ITENS(XLL_INDICEGRID, 11) / 100))
                    
                    If VFX_ITENS(XLL_INDICEGRID, 15) <> FunNulo(XLO_ITENSAF!aufo_cd_Codigo) Then
                        VFX_ITENS(XLL_INDICEGRID, 15) = VFX_ITENS(XLL_INDICEGRID, 15) & ", " & _
                                                        FunNulo(XLO_ITENSAF!aufo_cd_Codigo)
                    End If
                    
                End If
                XLO_ITENSAF.MoveNext
            Loop
            
            '7º Passo - Atualiza campos da Nota
            For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                XLF_VLMERCADORIA = XLF_VLMERCADORIA + (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5))
                XLF_VLIPI = XLF_VLIPI + VFX_ITENS(XGI_INDICE, 6)
            Next
            
            LblValMercadoria(0).Caption = FunFormtCasaDesc(FunNuloVal(XLF_VLMERCADORIA), 2)
            LblValMercadoria(1).Caption = FunFormtCasaDesc(FunNuloVal(XLF_VLMERCADORIA), 2)
            LblValIpi.Caption = FunFormtCasaDesc(FunNulo(XLF_VLIPI), 2)
            subAtualizaTotal
            TDBGrid1.ReBind
        End If
        
        XLO_ITENSAF.Close
        Set XLO_ITENSAF = Nothing
    End If
    
    TDBGrid1.Refresh
    Screen.MousePointer = vbDefault
End Sub

Private Sub Txttotnf_LostFocus()
    If Not IsNumeric(TxtTotNF.Text) Then
        MsgBox "O Total da NF tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtTotNF.Text = FunFormtCasaDesc("0", 2)
    Else
        TxtTotNF.Text = FunFormtCasaDesc(TxtTotNF.Text, 2)
    End If
End Sub



Private Sub TxtVlUnitarioItem_LostFocus()
    If Not IsNumeric(TxtVlUnitarioItem.Text) Then
        MsgBox "O Valor Unitário tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlUnitarioItem.Text = FunFormtCasaDesc("0", 0)
    Else
        If XFT_ESTOQUEENTRADA = 1 Then
            TxtVlUnitarioItem.Text = FunFormtCasaDesc(TxtVlUnitarioItem.Text, 0)
            TxtVlIpiItem.Text = CDbl(Trim(TxtVlUnitarioItem.Text)) * _
                                CDbl(Trim(TxtVlQuantidadeItem.Text)) * _
                                XFF_IPI / 100
            TxtVlIpiItem.Text = FunFormtCasaDesc(TxtVlIpiItem.Text, 2)
        Else
            TxtVlUnitarioItem.Text = FunFormtCasaDesc(TxtVlUnitarioItem.Text, 0)
        End If
    End If
End Sub
'ATUALIZA VALOR DO ITEM
Public Sub subAtualizaTotalItem()
'VARIAVEIS
    Dim XLD_VLMERCADORIA As Double
    Dim XLF_VLIPI As Double
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
            XLD_VLMERCADORIA = XLD_VLMERCADORIA + (VFX_ITENS(XGI_INDICE, 5) * VFX_ITENS(XGI_INDICE, 4))
            XLF_VLIPI = XLF_VLIPI + VFX_ITENS(XGI_INDICE, 6)
        End If
    Next
    LblValMercadoria(0).Caption = XLD_VLMERCADORIA
    LblValMercadoria(0).Caption = FunFormtCasaDesc(LblValMercadoria(0).Caption, 2)
    LblValMercadoria(1).Caption = LblValMercadoria(0).Caption
    If XFT_ESTOQUEENTRADA = 1 Then
        LblValIpi.Caption = XLF_VLIPI
        LblValIpi.Caption = FunFormtCasaDesc(LblValIpi.Caption, 2)
    End If
    subAtualizaTotal
End Sub

Public Sub subHabValores(XLB_Valor As Boolean)
    ChkFrete.Enabled = XLB_Valor
    TxtVlFrete.Enabled = XLB_Valor
    LblVlSeguro.Enabled = XLB_Valor
    TxtVlSeguro.Enabled = XLB_Valor
    LblVlOutrasDespesas.Enabled = XLB_Valor
    TxtVlOutrasDespesas.Enabled = XLB_Valor
    LblVlDescontos.Enabled = XLB_Valor
    TxtVlDesconto.Enabled = XLB_Valor
    LblVlIpi.Enabled = XLB_Valor
    FraIcms.Enabled = XLB_Valor
    LblVlBaseIcms.Enabled = XLB_Valor
    TxtVlBaseIcms.Enabled = XLB_Valor
    LblVlIcms.Enabled = XLB_Valor
    TxtVlIcms.Enabled = XLB_Valor
    LblTotalIcms.Enabled = XLB_Valor
    LblVlTotalIcms.Enabled = XLB_Valor
End Sub

Public Sub SubGravaItens(VLX_ITENS As XArray, XLL_CODENTRADA As Long)
'VARIAVEIS
    Dim XLO_ITEM        As ADODB.Recordset  'CONSULTA DE ITEMS
    Dim XLO_CONSIGNACAO As ADODB.Recordset  'CONSULTA DE CONSIGNAÇÃO
    Dim XLL_CODITEM     As Long

'SELECIONA LISTA DE ITENS E GRAVA NA TABELA E ITENS DE ENTRADA
'ABERTURA DAS QUERIES
    XGT_SQL = "SELECT * FROM Consignacoes"
    SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Dinamico

    'XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
              XLL_CODENTRADA
    'SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        'SELEÇÃO DOS ITENS
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
                  XLL_CODENTRADA
        If FunNuloVal(VLX_ITENS(XGI_INDICE, 12)) = 0 Then
            XGT_SQL = XGT_SQL & " AND mate_cd_Reduzido=" & VLX_ITENS(XGI_INDICE, 9) & _
                      " AND Fabr_cd_codigo=" & IIf(FunNuloVal(VLX_ITENS(XGI_INDICE, 7)) = 0, _
                      "Null", VLX_ITENS(XGI_INDICE, 7)) & _
                      " AND unfo_cd_UnidadeFornecimento='" & FunNulo(VLX_ITENS(XGI_INDICE, 3)) & _
                      "' AND iten_vl_UnitarioItem=" & FunTrataFloat(FunNuloVal(VLX_ITENS(XGI_INDICE, 5)))
        Else
            XGT_SQL = XGT_SQL & " AND iten_cd_Codigo = " & VLX_ITENS(XGI_INDICE, 12)
        End If
        SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
        'XLO_ITEM.Filter = XGT_SQL

        'VERIFICA SE ITEM ESTA EXCLUIDO
        If VLX_ITENS(XGI_INDICE, 10) <> "E" Then
            If XLO_ITEM.RecordCount = 0 Then
                'INCLUSÃO
                XLO_ITEM.AddNew
                XLO_ITEM!enma_nr_Ordem = XLL_CODENTRADA
                XLO_ITEM!mate_cd_Reduzido = VLX_ITENS(XGI_INDICE, 9)
                XLO_ITEM!iten_cd_Movestoque = FunPegaGuardaUltimo("E")
            Else
                'ALTERAÇÃO
                XLL_CODITEM = XLO_ITEM.Fields("iten_cd_Codigo")
            End If
            XLO_ITEM!fabr_cd_Codigo = IIf(FunNuloVal(VLX_ITENS(XGI_INDICE, 7)) = 0 Or _
                                          VLX_ITENS(XGI_INDICE, 7) = 0, Null, _
                                          VLX_ITENS(XGI_INDICE, 7))
            XLO_ITEM!unfo_cd_UnidadeFornecimento = VLX_ITENS(XGI_INDICE, 3)
            XLO_ITEM!iten_vl_Unitarioitem = CDbl(VLX_ITENS(XGI_INDICE, 5))
            XLO_ITEM!iten_vl_QuantItem = CDbl(VLX_ITENS(XGI_INDICE, 4))
            XLO_ITEM!iten_cd_NaturezaItem = XFT_NATITEM
            XLO_ITEM!iten_vl_PercIPI = VLX_ITENS(XGI_INDICE, 11)
            XLO_ITEM!iten_tx_ListaAF = VFX_ITENS(XGI_INDICE, 15)

            'GRAVA DATA DO MOVIMENTO A DEPENDER DA OPERAÇÃO
            If XFT_ESTOQUEENTRADA <> "7" Then
                XLO_ITEM!iten_dt_Movimento = DtpEntrega.Value
            Else
                XLO_CONSIGNACAO.Filter = "cons_nr_Ordem=" & CStr(VFX_ITENS(XGI_INDICE, 15)) & " AND " & _
                                         "mate_cd_reduzido = " & CStr(VLX_ITENS(XGI_INDICE, 9))
                If Not XLO_CONSIGNACAO.EOF Then
                    'Atualiza valor da entrada da NF de remessa com o valor faturado
                    XLO_CONSIGNACAO!cons_vl_vlentrada = CDbl(VLX_ITENS(XGI_INDICE, 5))
                    XLO_ITEM!iten_dt_Movimento = XLO_CONSIGNACAO!cons_dt_Remessa
                    XLO_ITEM!iten_nr_Remessa = VFX_ITENS(XGI_INDICE, 18)
                    XLO_CONSIGNACAO.Update
                    'Atualizar itens de Entrada utilizados nesta fatura com o valor unitário
                    'definido na fatura
                    Dim XLL_CODMATERIAL As Long
                    Dim XLL_ENTRADA As Long
                    Dim XLL_CODNOTA As Long
                    XLL_CODMATERIAL = XLO_CONSIGNACAO!mate_cd_Reduzido
                    XLL_ENTRADA = XLO_CONSIGNACAO!iten_cd_Codigo
                    XLL_CODNOTA = XLO_CONSIGNACAO!enma_nr_Ordem
                    XGT_SQL = "UPDATE ItensEntrada SET iten_vl_UnitarioItem =" & Str(CDbl(VLX_ITENS(XGI_INDICE, 5))) & _
                              " WHERE enma_nr_Ordem = " & XLL_CODNOTA & " AND " & _
                              "       mate_cd_reduzido = " & XLL_CODMATERIAL & " AND " & _
                              "       iten_cd_codigo = " & XLL_ENTRADA
                    Conexao.Execute XGT_SQL
                End If
            End If
            XLO_ITEM.Update
        Else
            'EXCLUI ITEM
            If XLO_ITEM.RecordCount <> 0 Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
    Next
    XLO_ITEM.Close
    Set XLO_ITEM = Nothing
    
    XLO_CONSIGNACAO.Close
    Set XLO_CONSIGNACAO = Nothing
    
End Sub

Public Function funGravaCondPagamento()
'variaveis
    'nota
    Dim XLT_MOVNOTA     As String
    Dim XLO_CONDPAG     As ADODB.Recordset
    'Dim XLL_NOTAFISCAL  As Long
    Dim XLL_FATURA      As Long
    Dim XLT_TIPOFATURA  As String
    Dim XLT_NLOTE       As String

    'distribicao
    Dim XLT_BANFORNC    As String
    Dim XLT_TIPPAGFORN  As String
    Dim XLT_CCEMPR      As String
    Dim XLT_PARCELA     As String
    Dim XLL_PARCELA     As Long
    Dim XLB_PARCELA     As Boolean
    Dim XLB_NOVAPARCELA As Boolean

    'distribuição
    Dim VLX_CONTCAT     As New XArrayDB
    Dim XLT_CONTCAT     As String
    Dim XLI_CATEGORIA   As Integer
    Dim XLB_CATEGORIA   As Boolean
    Dim XLF_VLNOTA      As Double
    Dim XLF_VLNOTAIPI   As Double
    Dim XLF_VLITEM      As Double
    Dim XLF_PCITEM      As Double
    Dim XLO_CATEGORIA   As ADODB.Recordset
    
    Dim XLI_RESULTADO   As Integer
    
    If XFT_ESTOQUEENTRADA <> 1 And XFT_ESTOQUEENTRADA <> 7 Then
        Exit Function
    End If
    
    funGravaCondPagamento = True

'LIMPANDO AS CONDIÇÕES PAGAMENTO
    If XInserir <> "I" Then
        XGT_SQL = "DELETE FROM condicoesPagamentoEntrada WHERE enma_nr_Ordem = " & _
        XFL_CODIGOENTRADA
        Conexao.Execute XGT_SQL
    End If

'GRAVA AS CONDIÇÕES DE PAGAMENTO
    If VFX_CONDPAGAMENTO(0, 0) <> Empty Then
        
        If VFX_CONDPAGAMENTO.UpperBound(1) = 0 Then
            If VFX_CONDPAGAMENTO(0, 0) <> "U" And _
               Round(CDbl(VFX_CONDPAGAMENTO(0, 3))) = Round(CDbl(LblVlTotalNotaFiscal.Caption)) Then
               VFX_CONDPAGAMENTO(0, 0) = "U"
               VFX_CONDPAGAMENTO(0, 1) = "Parcela Única"
               VFX_CONDPAGAMENTO(0, 4) = "U"
            End If
        End If
        subGravaVetor "CondicoesPagamentoEntrada", "cope_cd_Duplicata, cope_dt_Vencimento, " & _
                      "cope_vl_ValorDuplicata, cope_tx_Unica, enma_nr_Ordem", _
                      Array("T", "D", "N", "T", "N"), 4, Array(0, 2, 3, 4), " " & XFL_CODIGOENTRADA & " ", _
                      VFX_CONDPAGAMENTO, TDBGrid2

    Else
        If FunNulo(lblNotaFiscalFin.Caption) <> "" Then
            'SELECIONA A NOTA
            XFL_NOTAFISCAL = FunNuloVal(lblNotaFiscalFin.Caption)
            XGT_SQL = "SELECT nofi_nr_Fatura, nofi_tx_TipoFatura FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
            SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
            If Not XLO_CONDPAG.EOF Then
                XLL_FATURA = XLO_CONDPAG!nofi_nr_fatura
                
                'Não permite alterações no caso de uma nota que já tenha sido emitida fatura composta de notas
                'que não tenham tido condição de pagamento no Qualimat.
                If XInserir = "A" And XLL_FATURA > 0 And XLO_CONDPAG!nofi_tx_tipofatura = "3" Then
                    XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & _
                        lblNotaFiscalFin.Caption
                    SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                    
                    XLO_CONDPAG.Fields("nofi_nr_documento") = TxtNNotaFiscal.Text
                    XLO_CONDPAG.Fields("nofi_tx_serie") = TxtSerie.Text
                    XLO_CONDPAG.Fields("nofi_dt_entrada") = DtpEntrega.Value
                    XLO_CONDPAG.Fields("nofi_dt_emissao") = DtpEmissao.Value
                    XLO_CONDPAG.Update
                    XLO_CONDPAG.Close
                    Set XLO_CONDPAG = Nothing
                    
                    Exit Function
                End If
                '-------------------------------------------------------------
                
                'LIMPA DISTRIBUIÇÃO
                XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
                Conexao.Execute XGT_SQL
                
                'LIMPA DUPLICATA
                XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_nr_Fatura=" & XLL_FATURA
                Conexao.Execute XGT_SQL
                
                'LIMPA NOTA
                XGT_SQL = "DELETE FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
                Conexao.Execute XGT_SQL
                
                XGT_SQL = "UPDATE EntradaMateriais SET nofi_cd_NotaFiscal=NULL WHERE enma_nr_Ordem=" & _
                XFL_CODIGOENTRADA
                Conexao.Execute XGT_SQL
            End If
            XLO_CONDPAG.Close
            Set XLO_CONDPAG = Nothing
        End If

    End If
    
    If CboTipoDocumento.Text <> "NOTA CONTROLE ESTOQUE" Then
        
        'CASO O SISTEMA FINANCEIRO ESTEJA INTERLIGADO
        If XGB_PQUALIFIN Then
        
            'NOTA FISCAL -  INCLUSÃO OU ALTERAÇÃO
            
            If VFX_CONDPAGAMENTO(0, 0) <> Empty Then
                If XInserir = "I" Then
                    XLL_FATURA = FunPegaGuardaUltimo("F")
                ElseIf XInserir = "A" And XLL_FATURA = 0 Then
                    XLL_FATURA = FunPegaGuardaUltimo("F")
                End If
                If DatTipoDocumento.Recordset.Fields("tido_tx_duplicata") = 1 Then
                    XLT_TIPOFATURA = "1"
                Else
                    XLT_TIPOFATURA = "2"
                End If
            Else
                XLL_FATURA = 0
                XLT_TIPOFATURA = "4"
        
            End If
        
            If FunNulo(lblNotaFiscalFin.Caption) = "" Then
                XLT_MOVNOTA = "I"
                XGT_SQL = "SELECT * FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa & _
                          " AND nofi_cd_NotaFiscal = -1"
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                XLO_CONDPAG.AddNew
                XLO_CONDPAG.Fields("focl_cd_forncli") = cboFornecedor(0).BoundText
                XLO_CONDPAG.Fields("tido_cd_tipodoc") = CboTipoDocumento.BoundText
                XLO_CONDPAG.Fields("nofi_nr_fatura") = XLL_FATURA
            Else
                XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & _
                    lblNotaFiscalFin.Caption
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                XLT_MOVNOTA = "A"
                If XLO_CONDPAG.EOF Then
                    XLT_MOVNOTA = "I"
                    XGT_SQL = "SELECT * FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa & _
                              " AND nofi_cd_NotaFiscal = -1"
                    SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                    XLO_CONDPAG.AddNew
                    XLO_CONDPAG.Fields("focl_cd_forncli") = cboFornecedor(0).BoundText
                    XLO_CONDPAG.Fields("tido_cd_tipodoc") = CboTipoDocumento.BoundText
                    XLO_CONDPAG.Fields("nofi_nr_fatura") = XLL_FATURA
                Else
                    If XLO_CONDPAG.Fields("nofi_nr_fatura") = 0 And VFX_CONDPAGAMENTO(0, 0) <> Empty Then
                        XLL_FATURA = FunPegaGuardaUltimo("F")
                        XLO_CONDPAG.Fields("nofi_nr_fatura") = XLL_FATURA
                    End If
                End If
            End If
        
            XLO_CONDPAG.Fields("nofi_tx_PendEstoque") = IIf(OptNormal.Value = True, "N", "P")
            XLO_CONDPAG.Fields("nofi_nr_documento") = TxtNNotaFiscal.Text
            XLO_CONDPAG.Fields("nofi_tx_serie") = TxtSerie.Text
            XLO_CONDPAG.Fields("nofi_tx_status") = "C"
            XLO_CONDPAG.Fields("nofi_dt_entrada") = DtpEntrega.Value
            XLO_CONDPAG.Fields("nofi_dt_emissao") = DtpEmissao.Value
            
            If VFX_ITENS.UpperBound(1) > 1 Then
                XLO_CONDPAG.Fields("nofi_tx_historico") = "Materiais Diversos"
            Else
                XLO_CONDPAG.Fields("nofi_tx_historico") = "Material Comprado"
            End If
            
            XLO_CONDPAG.Fields("nofi_vl_valor") = LblVlTotalNotaFiscal.Caption
            XLO_CONDPAG.Fields("nofi_tx_tipomov") = "S"
            
            XLI_RESULTADO = FunNContas()
            
            If XLI_RESULTADO = 1 Then
                XLO_CONDPAG.Fields("nofi_tx_distribuir") = "N"
            ElseIf XLI_RESULTADO > 1 Then
                XLO_CONDPAG.Fields("nofi_tx_distribuir") = "S"
            Else
                funGravaCondPagamento = False
                Exit Function
            End If
            
            XLO_CONDPAG.Fields("nofi_tx_tipofatura") = XLT_TIPOFATURA
            XLO_CONDPAG.Fields("empr_cd_empresa") = PCodEmpresa
            XLO_CONDPAG.Update
                
            'PEGA O NUMERO DA NOTA FISCAL
            XFL_NOTAFISCAL = XLO_CONDPAG.Fields("nofi_cd_notafiscal")
            XLL_FATURA = XLO_CONDPAG.Fields("nofi_nr_fatura")
            
            If XLT_MOVNOTA = "I" Then
                XLT_NLOTE = Format(XFL_NOTAFISCAL, "00000") & "/" & Format(Now, "yy")
            Else
                XLT_NLOTE = LblNumLoteFinanceiro.Caption
            End If
            
            XLO_CONDPAG.Close
            Set XLO_CONDPAG = Nothing
                
            'GRAVA CODIGO DA NOTA NA TABELA DE ENTRADA
            XGT_SQL = "UPDATE EntradaMateriais SET nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL & _
                      ", enma_nr_NumeroLoteFinanceiro='" & XLT_NLOTE & _
                      "' WHERE enma_nr_Ordem=" & XFL_CODIGOENTRADA
            Conexao.Execute XGT_SQL
    
            'DUPLICATA
            'SELECIONA TABELA DE DUPLICATAS
            If Not (VFX_CONDPAGAMENTO(0, 0) = Empty) Then
                XLT_BANFORNC = IIf(FunBancoFornecedor(cboFornecedor(0).BoundText) = "", "NULL", _
                                   FunBancoFornecedor(cboFornecedor(0).BoundText))
                XLT_TIPPAGFORN = FunNuloVal(datFornecedor.Recordset.Fields("focl_tx_TipoPag"))
                
                If XLT_TIPPAGFORN = "0" Or XLT_TIPPAGFORN = "1" Or XLT_TIPPAGFORN = "2" Then
                    XLT_TIPPAGFORN = XLT_TIPPAGFORN + 1
                ElseIf XLT_TIPPAGFORN = "3" Then
                    XLT_TIPPAGFORN = "7"
                ElseIf XLT_TIPPAGFORN = "5" Then
                    XLT_TIPPAGFORN = "6"
                End If
                
                XLT_CCEMPR = IIf(FunContCorrEmpr() = "", "NULL", FunContCorrEmpr())
                XGT_SQL = "SELECT * FROM duplicatas WHERE dupl_nr_fatura = " & _
                          XLL_FATURA & " ORDER BY dupl_nr_duplicata"
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Estatico
                
                If XLO_CONDPAG.EOF Then
                    For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                        XGT_SQL = "INSERT duplicatas(dupl_nr_duplicata, dupl_tx_debcred, dupl_tx_status, " & _
                                  "dupl_dt_vencimento, dupl_vl_valor, bafo_cd_codigo, dupl_tx_TipoPagRec, " & _
                                  "coco_cd_codigo, dupl_nr_fatura) VALUES ('" & _
                                  VFX_CONDPAGAMENTO(XGI_INDICE, 0) & "', 'D', 'C', " & _
                                  FunNuloData(VFX_CONDPAGAMENTO(XGI_INDICE, 2), NomeSgbd) & ", " & _
                                  FunTrataFloat(VFX_CONDPAGAMENTO(XGI_INDICE, 3)) & ", " & _
                                  XLT_BANFORNC & ", " & XLT_TIPPAGFORN & ", " & _
                                  XLT_CCEMPR & ", " & _
                                  XLL_FATURA & ")"
                        Conexao.Execute XGT_SQL
                    Next
                Else
                    'exlui parcelas que estão no banco e não estão no grid
                    XLO_CONDPAG.MoveFirst
                    Do While Not XLO_CONDPAG.EOF
                        XLT_PARCELA = XLO_CONDPAG.Fields("dupl_nr_duplicata")
                        XLL_PARCELA = XLO_CONDPAG.Fields("dupl_cd_duplicata")
                        XLB_PARCELA = False
                        For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                            If VFX_CONDPAGAMENTO(XGI_INDICE, 0) = XLT_PARCELA And FunNulo(VFX_CONDPAGAMENTO(XGI_INDICE, 5)) <> "" Then
                                XLB_PARCELA = True
                                Exit For
                            End If
                        Next
                        If Not XLB_PARCELA Then
                            XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_cd_duplicata=" & _
                                      XLL_PARCELA
                            Conexao.Execute XGT_SQL
                        End If
                        XLO_CONDPAG.MoveNext
                    Loop
                    XLO_CONDPAG.Close
                    XLO_CONDPAG.Open
        
                    'atualiza banco de duplicatas
                    '(mantive desta forma para manter o desconto acréscimo da duplicata, caso já tenha sido cadastrado)
                    For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                        If Not XLO_CONDPAG.EOF Then XLO_CONDPAG.MoveFirst
                        If FunNulo(VFX_CONDPAGAMENTO(XGI_INDICE, 5)) <> "" Then
                            XLO_CONDPAG.Filter = "dupl_cd_duplicata=" & VFX_CONDPAGAMENTO(XGI_INDICE, 5)
                            If XLO_CONDPAG.EOF Then
                                XLB_NOVAPARCELA = True
                            Else
                                XLB_NOVAPARCELA = False
                            End If
                        Else
                            XLB_NOVAPARCELA = True
                        End If
                        If Not XLB_NOVAPARCELA Then
                            XGT_SQL = "UPDATE duplicatas " & _
                                         "SET dupl_dt_vencimento=" & FunNuloData(VFX_CONDPAGAMENTO(XGI_INDICE, 2), NomeSgbd) & _
                                           ", dupl_vl_valor = " & FunTrataFloat(VFX_CONDPAGAMENTO(XGI_INDICE, 3)) & " - dupl_vl_glosadevolucao" & _
                                           ", bafo_cd_codigo = " & XLT_BANFORNC & _
                                           ", dupl_tx_TipoPagRec = " & XLT_TIPPAGFORN & _
                                           ", coco_cd_codigo = " & XLT_CCEMPR & _
                                     " WHERE dupl_cd_duplicata=" & VFX_CONDPAGAMENTO(XGI_INDICE, 5)
                        Else
                            XGT_SQL = "INSERT duplicatas(dupl_nr_duplicata, dupl_tx_debcred, dupl_tx_status, " & _
                                  "dupl_dt_vencimento, dupl_vl_valor, bafo_cd_codigo, dupl_tx_TipoPagRec, " & _
                                  "coco_cd_codigo, dupl_nr_fatura) VALUES ('" & _
                                  VFX_CONDPAGAMENTO(XGI_INDICE, 0) & "', 'D', 'C', " & _
                                  FunNuloData(VFX_CONDPAGAMENTO(XGI_INDICE, 2), NomeSgbd) & ", " & _
                                  FunTrataFloat(VFX_CONDPAGAMENTO(XGI_INDICE, 3)) & ", " & _
                                  XLT_BANFORNC & ", " & XLT_TIPPAGFORN & ", " & _
                                  XLT_CCEMPR & ", " & _
                                  XLL_FATURA & ")"
                        End If
                        Conexao.Execute XGT_SQL
                    Next
                End If
                XLO_CONDPAG.Close
                Set XLO_CONDPAG = Nothing
            End If
    
            'DISTRIBUIÇÃO
            'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VELOR
            VLX_CONTCAT.ReDim 0, 0, 0, 2
            For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                    XLT_CONTCAT = funContCat(VFX_ITENS(XGI_INDICE, 13))
                    If VLX_CONTCAT(0, 0) = Empty Then
                        VLX_CONTCAT(0, 0) = XLT_CONTCAT
                        XLI_CATEGORIA = 0
                    Else
                        XLB_CATEGORIA = False
                        For XLI_CATEGORIA = 0 To VLX_CONTCAT.UpperBound(1)
                            If VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT Then
                                XLB_CATEGORIA = True
                            End If
                        Next
                        If Not XLB_CATEGORIA Then
                            VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                            XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                            VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT
                        End If
                    End If
                End If
            Next
    
            'PEGA O VALOR TOTAL DA NOTA
            If ChkFrete.Value = 1 Then
                XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlFrete.Text) + _
                              CDbl(TxtVlSeguro.Text) + CDbl(TxtVlOutrasDespesas.Text) + _
                              CDbl(LblValIpi.Caption)) - CDbl(TxtVlDesconto.Text)
            Else
                XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlSeguro.Text) + _
                              CDbl(TxtVlOutrasDespesas.Text) + CDbl(LblValIpi.Caption)) - _
                              CDbl(TxtVlDesconto.Text)
            End If
            
            'SELECIONA VALOR TOTAL DA NOTA MAIS IPI
            XLF_VLNOTAIPI = CDbl(LblValMercadoria(0).Caption) + CDbl(LblValIpi.Caption)
            
            'SELECIONA O VALOR DO ITEM NA NOTA
            For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                    'Foi acrescentada a função Round para resolver problemas de aproximação na Costa Andrade.
                    XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) + _
                                (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5) * _
                                 (VFX_ITENS(XGI_INDICE, 11) / 100))
                                 
                    XLF_PCITEM = (XLF_VLITEM / XLF_VLNOTAIPI)
                    XLT_CONTCAT = funContCat(VFX_ITENS(XGI_INDICE, 13))
                    For XLI_CATEGORIA = 0 To VLX_CONTCAT.UpperBound(1)
                        If VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT Then
                            VLX_CONTCAT(XLI_CATEGORIA, 1) = VLX_CONTCAT(XLI_CATEGORIA, 1) + XLF_PCITEM
                            VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + (XLF_VLNOTA * XLF_PCITEM)
                            Exit For
                        End If
                    Next
                End If
            Next
    
            'GRAVA AS DISTRIBUIÇÕES
            XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_NotaFiscal=" & XFL_NOTAFISCAL
            Conexao.Execute XGT_SQL
            Dim XLF_TOTALDISTRIB As Currency
            For XGI_INDICE = 0 To VLX_CONTCAT.UpperBound(1)
                If (CCur(LblVlTotalNotaFiscal.Caption) - CCur(((VLX_CONTCAT(XGI_INDICE, 2) * 100) \ 1) / 100)) = 0.01 Then
                    VLX_CONTCAT(XGI_INDICE, 2) = (((VLX_CONTCAT(XGI_INDICE, 2) * 100) \ 1) / 100) + 0.01
                ElseIf (CCur(LblVlTotalNotaFiscal.Caption) - CCur(((VLX_CONTCAT(XGI_INDICE, 2) * 100) \ 1) / 100)) = -0.01 Then
                    VLX_CONTCAT(XGI_INDICE, 2) = (((VLX_CONTCAT(XGI_INDICE, 2) * 100) \ 1) / 100) - 0.01
                End If
                
                XGT_SQL = "INSERT distribuicao(cere_cd_pcr, nofi_cd_notafiscal, " & _
                "plco_cd_conta, dist_vl_valor) VALUES('" & XFT_CODALMOXARIFADO & "', " & _
                XFL_NOTAFISCAL & ", '" & VLX_CONTCAT(XGI_INDICE, 0) & "', " & _
                FunTrataFloat(VLX_CONTCAT(XGI_INDICE, 2)) & ")"
                Conexao.Execute XGT_SQL
            Next
        End If
    End If
End Function

Public Sub subGravaCondPagFob()
'variaveis
    'nota
    Dim XLT_MOVNOTA     As String
    Dim XLO_CONDPAG     As ADODB.Recordset
    Dim XLL_NOTAFISCAL  As Long
    Dim XLL_FATURA      As Long
    Dim XLT_NLOTE       As String

    'distribuicao
    Dim XLT_BANFORNC    As String
    Dim XLT_TIPPAGFORN  As String
    Dim XLT_CCEMPR      As String
    Dim XLT_PARCELA     As String
    Dim XLL_PARCELA     As Long
    Dim XLB_PARCELA     As Boolean
    Dim XLB_NOVAPARCELA As Boolean

    'distribuição
    Dim VLX_CONTCAT     As New XArrayDB
    Dim XLT_CONTCAT     As String
    Dim XLI_CATEGORIA   As Integer
    Dim XLB_CATEGORIA   As Boolean
    Dim XLF_VLNOTA      As Double
    Dim XLF_VLNOTAIPI   As Double
    Dim XLF_VLITEM      As Double
    Dim XLF_PCITEM      As Double
    Dim XLO_CATEGORIA   As ADODB.Recordset
    
    If XFT_ESTOQUEENTRADA <> "1" Then
        Exit Sub
    End If
    
    'LIMPANDO AS CONDIÇÕES PAGAMENTO
    If XInserir <> "I" Then
        XGT_SQL = "DELETE FROM CondicoesPagamentoFOB WHERE enma_nr_Ordem = " & _
        XFL_CODIGOENTRADA
        Conexao.Execute XGT_SQL
    End If

'GRAVA AS CONDIÇÕES DE PAGAMENTO
    If VFX_CONDPAGFOB(0, 0) <> Empty Then
        If VFX_CONDPAGFOB.UpperBound(1) = 0 Then
            If VFX_CONDPAGFOB(0, 0) <> "U" And _
               Round(CDbl(VFX_CONDPAGFOB(0, 3))) = Round(CDbl(TxtVlFrete.Text)) Then
               VFX_CONDPAGFOB(0, 0) = "U"
               VFX_CONDPAGFOB(0, 1) = "Parcela Única"
               VFX_CONDPAGFOB(0, 4) = "U"
            End If
        End If

        subGravaVetor "CondicoesPagamentoFOB", "cpfo_cd_Duplicata, cpfo_dt_Vencimento, " & _
                      "cpfo_vl_ValorDuplicata, cpfo_tx_Unica, enma_nr_Ordem", _
                      Array("T", "D", "N", "T", "N"), 4, Array(0, 2, 3, 4), " " & XFL_CODIGOENTRADA & " ", _
                      VFX_CONDPAGFOB, TDBGrid2

        'CASO O SISTEMA FINANCEIRO ESTEJA INTERLIGADO
        If XGB_PQUALIFIN Then
            
            'NOTA FISCAL -  INCLUSÃO OU ALTERAÇÃO
            If FunNulo(LblNFiscalFobFin.Caption) = "" Then
                XLT_MOVNOTA = "I"
                XGT_SQL = "SELECT * FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa & _
                          " AND nofi_cd_NotaFiscal = -1"
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                XLO_CONDPAG.AddNew
                XLO_CONDPAG.Fields("focl_cd_forncli") = CboFornFob.BoundText
                XLO_CONDPAG.Fields("tido_cd_tipodoc") = CboTipoDocFob.BoundText
                XLO_CONDPAG.Fields("nofi_nr_fatura") = FunPegaGuardaUltimo("F")
            Else
                XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & _
                    LblNFiscalFobFin.Caption
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
                XLT_MOVNOTA = "A"
            End If
            If Not XLO_CONDPAG.EOF Then
                XLO_CONDPAG.Fields("nofi_nr_documento") = IIf(FunNulo(TxtNotaFob.Text) <> "", _
                    TxtNotaFob.Text, Format(Chave, "0000000") & "/" & Format(Date, "YY"))
                XLO_CONDPAG.Fields("nofi_tx_serie") = IIf(FunNulo(TxtSerieFob.Text) <> "", _
                    FunNulo(TxtSerieFob.Text), "FOB")
                XLO_CONDPAG.Fields("nofi_tx_status") = "C"
                XLO_CONDPAG.Fields("nofi_dt_entrada") = DtpEntrega.Value
                XLO_CONDPAG.Fields("nofi_dt_emissao") = DtpEmissaoFob.Value
                XLO_CONDPAG.Fields("nofi_tx_historico") = "Frete FOB - NF " & _
                    IIf(FunNulo(TxtNNotaFiscal.Text) <> "", TxtNNotaFiscal.Text, Format(XFL_CODIGOENTRADA, "0000000") & _
                    "/" & Format(Date, "YY")) & "-" & IIf(FunNulo(TxtSerie.Text) <> "", _
                    FunNulo(TxtSerie.Text), "U")
                XLO_CONDPAG.Fields("nofi_vl_valor") = TxtVlFreteFob.Text
                XLO_CONDPAG.Fields("nofi_tx_tipomov") = "S"
                If FunNContas() = 1 Then
                    XLO_CONDPAG.Fields("nofi_tx_distribuir") = "N"
                Else
                    XLO_CONDPAG.Fields("nofi_tx_distribuir") = "S"
                End If
                If DatTipoDocumento.Recordset.Fields("tido_tx_duplicata") = 1 Then
                    XLO_CONDPAG.Fields("nofi_tx_tipofatura") = "1"
                Else
                    XLO_CONDPAG.Fields("nofi_tx_tipofatura") = "2"
                End If
                XLO_CONDPAG.Fields("empr_cd_empresa") = PCodEmpresa
                XLO_CONDPAG.Fields("nofi_tx_PendEstoque") = IIf(OptNFreteFob.Value = True, "N", "P")
                XLO_CONDPAG.Update
    
                'PEGA O NUMERO DA NOTA FISCAL
                XLL_NOTAFISCAL = XLO_CONDPAG.Fields("nofi_cd_notafiscal")
                XLL_FATURA = XLO_CONDPAG.Fields("nofi_nr_fatura")
                XLO_CONDPAG.Close
                    
                'GRAVA CODIGO DA NOTA NA TABELA DE ENTRADA
                XGT_SQL = "UPDATE FretesFob SET nofi_cd_NotaFiscal=" & XLL_NOTAFISCAL & _
                          " WHERE enma_nr_Ordem=" & XFL_CODIGOENTRADA
                Conexao.Execute XGT_SQL
        
                'DUPLICATA
                'SELECIONA TABELA DE DUPLICATAS
                XLT_BANFORNC = IIf(FunBancoFornecedor(CboFornFob.BoundText) = "", "NULL", _
                                   FunBancoFornecedor(CboFornFob.BoundText))
                XLT_TIPPAGFORN = FunNulo(DatFornServico.Recordset.Fields("focl_tx_TipoPag"))
                If XLT_TIPPAGFORN = "0" Or XLT_TIPPAGFORN = "1" Or XLT_TIPPAGFORN = "2" Then
                    XLT_TIPPAGFORN = XLT_TIPPAGFORN + 1
                ElseIf XLT_TIPPAGFORN = "3" Then
                    XLT_TIPPAGFORN = "7"
                ElseIf XLT_TIPPAGFORN = "5" Then
                    XLT_TIPPAGFORN = "6"
                End If
                XLT_CCEMPR = IIf(FunContCorrEmpr() = "", "NULL", FunContCorrEmpr())
                XGT_SQL = "SELECT * FROM duplicatas WHERE dupl_nr_fatura = " & _
                          XLL_FATURA & " ORDER BY dupl_nr_duplicata"
                SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Estatico
                If XLO_CONDPAG.EOF Then
                    For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                        XGT_SQL = "INSERT duplicatas(dupl_nr_duplicata, dupl_tx_debcred, dupl_tx_status, " & _
                                  "dupl_dt_vencimento, dupl_vl_valor, bafo_cd_codigo, dupl_tx_TipoPagRec, " & _
                                  "coco_cd_codigo, dupl_nr_fatura) VALUES ('" & _
                                  VFX_CONDPAGFOB(XGI_INDICE, 0) & "', 'D', 'C', " & _
                                  FunNuloData(VFX_CONDPAGFOB(XGI_INDICE, 2), NomeSgbd) & ", " & _
                                  FunTrataFloat(VFX_CONDPAGFOB(XGI_INDICE, 3)) & ", " & _
                                  XLT_BANFORNC & ", " & XLT_TIPPAGFORN & ", " & _
                                  XLT_CCEMPR & ", " & _
                                  XLL_FATURA & ")"
                        Conexao.Execute XGT_SQL
                    Next
                Else
        
                    'exlui parcelas que estão no banco e não estão no grid
                    XLO_CONDPAG.MoveFirst
                    Do While Not XLO_CONDPAG.EOF
                        XLT_PARCELA = XLO_CONDPAG.Fields("dupl_nr_duplicata")
                        XLL_PARCELA = XLO_CONDPAG.Fields("dupl_cd_duplicata")
                        XLB_PARCELA = False
                        For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                            If VFX_CONDPAGFOB(XGI_INDICE, 0) = XLT_PARCELA Then
                                XLB_PARCELA = True
                                Exit For
                            End If
                        Next
                        If Not XLB_PARCELA Then
                            XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_cd_duplicata=" & _
                                      XLL_PARCELA
                            Conexao.Execute XGT_SQL
                            XLO_CONDPAG.Close
                            XLO_CONDPAG.Open
                        End If
                        If Not XLO_CONDPAG.EOF Then
                            XLO_CONDPAG.MoveNext
                        End If
                    Loop
                    XLO_CONDPAG.Close
                    XLO_CONDPAG.Open
    
                    'atualiza banco de duplicatas
                    For XGI_INDICE = 0 To VFX_CONDPAGFOB.UpperBound(1)
                        If Not XLO_CONDPAG.EOF Then
                            XLO_CONDPAG.MoveFirst
                        End If
                        If FunNulo(VFX_CONDPAGFOB(XGI_INDICE, 5)) <> "" Then
                            XLO_CONDPAG.Filter = "dupl_cd_duplicata=" & VFX_CONDPAGFOB(XGI_INDICE, 5)
                            If XLO_CONDPAG.EOF Then
                                XLB_NOVAPARCELA = True
                            Else
                                XLB_NOVAPARCELA = False
                            End If
                        Else
                            XLB_NOVAPARCELA = True
                        End If
                        If Not XLB_NOVAPARCELA Then
                            XGT_SQL = "UPDATE duplicatas SET dupl_dt_vencimento=" & _
                            FunNuloData(VFX_CONDPAGFOB(XGI_INDICE, 2), NomeSgbd) & _
                            ", dupl_vl_valor = " & FunTrataFloat(VFX_CONDPAGFOB(XGI_INDICE, 3)) & _
                            " WHERE dupl_cd_duplicata=" & VFX_CONDPAGFOB(XGI_INDICE, 5)
                        Else
                            XGT_SQL = "INSERT duplicatas(dupl_nr_duplicata, dupl_tx_debcred, dupl_tx_status, " & _
                                  "dupl_dt_vencimento, dupl_vl_valor, bafo_cd_codigo, dupl_tx_TipoPagRec, " & _
                                  "coco_cd_codigo, dupl_nr_fatura) VALUES ('" & _
                                  VFX_CONDPAGFOB(XGI_INDICE, 0) & "', 'D', 'C', " & _
                                  FunNuloData(VFX_CONDPAGFOB(XGI_INDICE, 2), NomeSgbd) & ", " & _
                                  FunTrataFloat(VFX_CONDPAGFOB(XGI_INDICE, 3)) & ", " & _
                                  XLT_BANFORNC & ", " & XLT_TIPPAGFORN & ", " & _
                                  XLT_CCEMPR & ", " & _
                                  XLL_FATURA & ")"
                        End If
                        Conexao.Execute XGT_SQL
                    Next
                End If
                XLO_CONDPAG.Close
    
                'DISTRIBUIÇÃO
                'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VELOR
                VLX_CONTCAT.ReDim 0, 0, 0, 2
                For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                    If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                        XLT_CONTCAT = funContCat(VFX_ITENS(XGI_INDICE, 13))
                        If VLX_CONTCAT(0, 0) = Empty Then
                            VLX_CONTCAT(0, 0) = XLT_CONTCAT
                            XLI_CATEGORIA = 0
                        Else
                            XLB_CATEGORIA = False
                            For XLI_CATEGORIA = 0 To VLX_CONTCAT.UpperBound(1)
                                If VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT Then
                                    XLB_CATEGORIA = True
                                End If
                            Next
                            If Not XLB_CATEGORIA Then
                                VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                                XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                                VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT
                            End If
                        End If
                    End If
                Next
    
                'PEGA O VALOR TOTAL DA NOTA
                If ChkFrete.Value = 1 Then
                    XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlFrete.Text) + _
                                  CDbl(TxtVlSeguro.Text) + CDbl(TxtVlOutrasDespesas.Text) + _
                                  CDbl(LblValIpi.Caption)) - CDbl(TxtVlDesconto.Text)
                Else
                    XLF_VLNOTA = (CDbl(LblValMercadoria(0).Caption) + CDbl(TxtVlSeguro.Text) + _
                                  CDbl(TxtVlOutrasDespesas.Text) + CDbl(LblValIpi.Caption)) - _
                                  CDbl(TxtVlDesconto.Text)
                End If
                'SELECIONA VALOR TOTAL DA NOTA MAIS IPI
                XLF_VLNOTAIPI = CDbl(LblValMercadoria(0).Caption) + CDbl(LblValIpi.Caption)
    
                'SELECIONO O VALOR DO ITEM NA NOTA
                For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                    If VFX_ITENS(XGI_INDICE, 10) <> "E" Then
                        XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) + _
                                    ((VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5)) * _
                                     (VFX_ITENS(XGI_INDICE, 11) / 100))
                        XLF_PCITEM = XLF_VLITEM / XLF_VLNOTAIPI
                        XLT_CONTCAT = funContCat(VFX_ITENS(XGI_INDICE, 13))
                        For XLI_CATEGORIA = 0 To VLX_CONTCAT.UpperBound(1)
                            If VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTCAT Then
                                VLX_CONTCAT(XLI_CATEGORIA, 1) = VLX_CONTCAT(XLI_CATEGORIA, 1) + XLF_PCITEM
                                VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + (CDbl(TxtVlFreteFob) * XLF_PCITEM)
                                Exit For
                            End If
                        Next
                    End If
                Next
    
                'GRAVA AS DISTRIBUIÇÕES
                XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_NotaFiscal=" & XLL_NOTAFISCAL
                Conexao.Execute XGT_SQL
                For XGI_INDICE = 0 To VLX_CONTCAT.UpperBound(1)
                    XGT_SQL = "INSERT distribuicao(cere_cd_pcr, nofi_cd_notafiscal, " & _
                    "plco_cd_conta, dist_vl_valor) VALUES('" & XFT_CODALMOXARIFADO & "', " & _
                    XLL_NOTAFISCAL & ", '" & VLX_CONTCAT(XGI_INDICE, 0) & "', " & _
                    FunTrataFloat(VLX_CONTCAT(XGI_INDICE, 2)) & ")"
                    Conexao.Execute XGT_SQL
                    
                    
'                    XGT_SQL = "SELECT * FROM distribuicao WHERE cere_cd_pcr='" & XFT_CODALMOXARIFADO & _
'                    "' AND nofi_cd_notafiscal=" & XLL_NOTAFISCAL & " AND plco_cd_conta='" & _
'                    VLX_CONTCAT(XGI_INDICE, 0) & "'"
'                    SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
'                    If XLO_CATEGORIA.EOF Then
'                        XGT_SQL = "INSERT distribuicao(cere_cd_pcr, nofi_cd_notafiscal, " & _
'                        "plco_cd_conta, dist_vl_valor) VALUES('" & XFT_CODALMOXARIFADO & "', " & _
'                        XLL_NOTAFISCAL & ", '" & VLX_CONTCAT(XGI_INDICE, 0) & "', " & _
'                        FunTrataFloat(VLX_CONTCAT(XGI_INDICE, 2)) & ")"
'                    Else
'                        XGT_SQL = "UPDATE distribuicao SET dist_vl_valor=" & FunTrataFloat(VLX_CONTCAT(XGI_INDICE, 2)) & _
'                        " WHERE cere_cd_pcr='" & XFT_CODALMOXARIFADO & "' AND nofi_cd_notafiscal= " & XLL_NOTAFISCAL & _
'                        " AND plco_cd_conta='" & VLX_CONTCAT(XGI_INDICE, 0) & "'"
'                    End If
'                    Conexao.Execute XGT_SQL
'                    XLO_CATEGORIA.Close
                Next
            End If
        End If
    Else
        If FunNulo(LblNFiscalFobFin.Caption) <> "" Then
            'SELECIONA A NOTA
            XLL_NOTAFISCAL = FunNuloVal(LblNFiscalFobFin.Caption)
            XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & XLL_NOTAFISCAL
            SubQOpenRecordset XLO_CONDPAG, XGT_SQL, Dinamico
            If Not XLO_CONDPAG.EOF Then
                XLL_FATURA = XLO_CONDPAG!nofi_nr_fatura
                
                'LIMPA DISTRIBUIÇÃO
                XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_NotaFiscal=" & XLL_NOTAFISCAL
                Conexao.Execute XGT_SQL
                
                'LIMPA DUPLICATA
                XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_nr_Fatura=" & XLL_FATURA
                Conexao.Execute XGT_SQL
                
                'LIMPA NOTA
                XGT_SQL = "DELETE FROM NotasFiscais WHERE nofi_cd_NotaFiscal=" & XLL_NOTAFISCAL
                Conexao.Execute XGT_SQL
                
                XGT_SQL = "UPDATE FretesFob SET nofi_cd_NotaFiscal=NULL WHERE enma_nr_Ordem=" & _
                XFL_CODIGOENTRADA
                Conexao.Execute XGT_SQL
            End If
            XLO_CONDPAG.Close
            Set XLO_CONDPAG = Nothing
        End If
    End If
End Sub


'RETORNA O CODIGO DA PARCELA
Public Function FunCodParcela(XLT_CODPARCELAS As String, _
                              XLT_TIPO As String)
    If XLT_TIPO = "U" Then
        FunCodParcela = "Parcela Única"
    Else
        FunCodParcela = Trim(Str(Asc(XLT_CODPARCELAS) - 64)) & "ª Parcela"
    End If
End Function

Public Sub subGravaApl(XLL_ENTRADA As Long, _
                       VLX_ITENS As XArrayDB, _
                       XLT_ALMOXARIFADO As String, _
                       XLT_DESTINO As String, _
                       XLT_SITUACAO As String, _
                       XLD_MOVIMENTO As Date)

'PARAMETROS
    'XLL_ENTRADA        - CODIGO DA ENTRADA
    'VLX_ITENS          - LISTA DE ITENS
    'XLT_ALMOXARIFADO   - ALMOXARIFADO ORIGEM - CR
    'XLT_DESTINO        - CR DESTINO DA APLICACAO DIRETA
    'XLT_SITUAÇÃO       - I INCLUSÃO, A-ALTERACAO, E-EXCLUSÃO
    'XLD_MOVIMENTO      - DATA DO MOVIMENTO

'VARIAVEIS
    Dim VLX_ITENSAPL    As New XArrayDB     'NOVO ARRAY CONTENDO A TOTALIZAÇÃO DOS MATERIAIS
    Dim VLX_ITEMSLSAI   As New XArrayDB     'ARRAY PARA CALCULO DO SALDO
    Dim XLL_CODITEM     As Long             'INDICE DE PESQUISA NO ARRAY VLX_ITENSAPL
    Dim XLO_APL         As ADODB.Recordset  'QUERY DA APLICACAO DIRETA
    Dim XLF_VLSAIDA     As Double           'VALOR TOTAL DA SAIDA
    Dim XLL_CODSAIDA    As Long             'CODIGO DA SAIDA
    Dim XLO_ITEM        As ADODB.Recordset  'QUERY DO ITENS DA APL DIRETA
    Dim XLO_ENTRADA     As ADODB.Recordset  'QUERY PARA CR DESTINO QUE CONTROLA ESTOQUE
    Dim XLL_CODENTRADA  As Long             'CODIGO DA ENTRADA EM CR QUE CONTROLA ESTOQUE
    Dim XLT_NUMREQ      As String

'ORDERNA VETOR ORIGEM
    VLX_ITENS.QuickSort VLX_ITENS.LowerBound(1), VLX_ITENS.UpperBound(1), _
                        9, XORDER_ASCEND, XTYPE_LONG, _
                        7, XORDER_ASCEND, XTYPE_LONG, _
                        3, XORDER_ASCEND, XTYPE_STRING, _
                        5, XORDER_ASCEND, XTYPE_DOUBLE


'TOTALIZA OS ITENS DE MATERIAIS IGUAIS
    VLX_ITENSAPL.ReDim 0, 0, 0, 5
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        If VLX_ITENSAPL(0, 0) = Empty Then
            XLL_CODITEM = VLX_ITENSAPL.UpperBound(1)
        Else
            If VLX_ITENSAPL(XLL_CODITEM, 0) <> VLX_ITENS(XGI_INDICE, 9) Then
                VLX_ITENSAPL.Insert 1, VLX_ITENSAPL.UpperBound(1) + 1
                XLL_CODITEM = VLX_ITENSAPL.UpperBound(1)
            End If
        End If
        'COD MATERIAL
        VLX_ITENSAPL(XLL_CODITEM, 0) = VLX_ITENS(XGI_INDICE, 9)
        'NATUREZA MATERIAL
        VLX_ITENSAPL(XLL_CODITEM, 1) = VLX_ITENS(XGI_INDICE, 14)
        'UN CONTROLE
        VLX_ITENSAPL(XLL_CODITEM, 2) = funUnPadrao(VLX_ITENS(XGI_INDICE, 9))
        'TOTAL DA QUANTIDADE DE SAIDA
        VLX_ITENSAPL(XLL_CODITEM, 3) = CDbl(FunNuloVal(VLX_ITENSAPL(XLL_CODITEM, 3))) + _
                                       CDbl(FunConverteUnContrPadrao(VLX_ITENS(XGI_INDICE, 9), _
                                                                     VLX_ITENS(XGI_INDICE, 3), _
                                                                     VLX_ITENS(XGI_INDICE, 4)))
        'CUSTO MÉDIO NACIONAL
        VLX_ITENSAPL(XLL_CODITEM, 4) = FunValSaldoCMMaterial(XLT_ALMOXARIFADO, _
            VLX_ITENS(XGI_INDICE, 9), 5, DtpEntrega.Value)
        'CUSTO INDEXADO
        VLX_ITENSAPL(XLL_CODITEM, 5) = FunValSaldoCMMaterial(XLT_ALMOXARIFADO, _
            VLX_ITENS(XGI_INDICE, 9), 6, DtpEntrega.Value)
    Next

'SELECIONA INFORMAÇÕES E GERA A SAIDA
    If XLT_SITUACAO = "I" Then
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = -1"
        SubQOpenRecordset XLO_APL, XGT_SQL, Dinamico
        XLO_APL.AddNew
        XLO_APL!enma_nr_Ordem = XLL_ENTRADA
        XLO_APL!cere_cd_PcrOrigem = XLT_ALMOXARIFADO
        XLO_APL!cere_cd_PcrDestino = XLT_DESTINO
'A condicional XLT_DESTINO = XFT_CODALMOXARIFADO foi usada para permitir fazer aplicação direta
'no próprio almoxarifado - gravando uma entrada e uma saída
        If DatCrDestino.Recordset!cere_bl_ContrAlmoxarifado = "N" Or XLT_DESTINO = XFT_CODALMOXARIFADO Then
            XLO_APL!sama_cd_NaturezaDocumento = "4"
        Else
            XLO_APL!sama_cd_NaturezaDocumento = "1"
        End If
        If DatCrDestino.Recordset!cere_bl_ContrAlmoxarifado = "S" And XLT_DESTINO <> XFT_CODALMOXARIFADO Then
            XLO_APL!sama_tx_AplicacaoDireta = "T"
        Else
            XLO_APL!sama_tx_AplicacaoDireta = "C"
            XLO_APL!sama_tx_entregue = "S"
        End If
    Else
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE enma_nr_Ordem=" & XLL_ENTRADA
        SubQOpenRecordset XLO_APL, XGT_SQL, Dinamico
    End If

'TOTALIZA VALOR DA SAIDA
    For XGI_INDICE = 0 To VLX_ITENSAPL.UpperBound(1)
        XLF_VLSAIDA = XLF_VLSAIDA + (VLX_ITENSAPL(XGI_INDICE, 4) * VLX_ITENSAPL(XGI_INDICE, 3))
    Next
'GRAVA INFORMAÇÕES DA SAIDA
    XLO_APL!sama_dt_Saida = XLD_MOVIMENTO
    XLO_APL!func_cd_operador = func_cd_operador
    XLO_APL!sama_vl_TotalSaida = XLF_VLSAIDA
    XLO_APL.Update

'PEGA NUMERO DA SAIDA PARA GERA O NUMERO DA REQUISICAO E NOTA FISCAL
    XLT_NUMREQ = CStr(FunChecarNumRM())
    XLL_CODSAIDA = XLO_APL!sama_nr_Ordem
    XLO_APL.Close
    Set XLO_APL = Nothing
    
    If XInserir = "I" Then
        XGT_SQL = "UPDATE SaidaMateriais SET " & _
                     "sama_nr_Requisicao='" & XLT_NUMREQ & "', " & _
                     "sama_nr_NotaFiscal='" & Format(XLL_CODSAIDA, "0000000/") & Format(XLD_MOVIMENTO, "YY") & "', " & _
                     "sama_nr_Serie='U' " & _
                  "WHERE sama_nr_Ordem=" & XLL_CODSAIDA
        Conexao.Execute XGT_SQL
    End If
 
'GRAVA ITENS DE SAIDA
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XLL_CODSAIDA
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    For XGI_INDICE = 0 To VLX_ITENSAPL.UpperBound(1)
        XLO_ITEM.Filter = "mate_cd_Reduzido = " & VLX_ITENSAPL(XGI_INDICE, 0)
        If XLO_ITEM.EOF Then
            XLO_ITEM.AddNew
            XLO_ITEM!sama_nr_Ordem = XLL_CODSAIDA
            XLO_ITEM!mate_cd_Reduzido = VLX_ITENSAPL(XGI_INDICE, 0)
            XLO_ITEM!itsa_cd_Movestoque = FunPegaGuardaUltimo("E")
        End If
        XLO_ITEM!itsa_cd_NaturezaItem = VLX_ITENSAPL(XGI_INDICE, 1)
        XLO_ITEM!unfo_cd_UnidadeFornecimento = VLX_ITENSAPL(XGI_INDICE, 2)
        XLO_ITEM!itsa_vl_QuantSaida = VLX_ITENSAPL(XGI_INDICE, 3)
        XLO_ITEM!itsa_vl_Unitario = VLX_ITENSAPL(XGI_INDICE, 4)
        XLO_ITEM!itsa_vl_CustoIndexador = VLX_ITENSAPL(XGI_INDICE, 5)
        XLO_ITEM!itsa_dt_Movimento = XLD_MOVIMENTO
        XLO_ITEM.Update
    Next
    XLO_ITEM.Close
    Set XLO_ITEM = Nothing

    'CARREGA VETOR PARA CALCULO DE SALDO
'    VLX_ITEMSLSAI.ReDim 0, VLX_ITENSAPL.UpperBound(1), 0, 15
'    VLX_ITEMSLSAI.Clear
'    For XGI_INDICE = 0 To VLX_ITENSAPL.UpperBound(1)
'        VLX_ITEMSLSAI(XGI_INDICE, 6) = VLX_ITENSAPL(XGI_INDICE, 0)
'        VLX_ITEMSLSAI(XGI_INDICE, 2) = VLX_ITENSAPL(XGI_INDICE, 2)
'        VLX_ITEMSLSAI(XGI_INDICE, 10) = VLX_ITENSAPL(XGI_INDICE, 3)
'        VLX_ITEMSLSAI(XGI_INDICE, 11) = 0
'        VLX_ITEMSLSAI(XGI_INDICE, 12) = 0
'    Next

    'atualiza saldo e custo medio
    If XInserir = "I" Then
        If DtpEntrega.Value >= XFD_ULTENTRADA Then  'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
            SubInclusaoSalCMSaida XLL_CODSAIDA, XFT_CODALMOXARIFADO
        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
            SubSaldoCMTotal VLX_ITENS, False, DtpEntrega.Value
        End If
    Else
        If XFD_DATENTRADA <> DtpEntrega.Value Or _
           CDbl(XFF_VLENTRADA) <> CDbl(LblVlTotalNotaFiscal.Caption) Or _
           CDbl(XFF_VLFRETEFOB) <> CDbl(TxtVlFreteFob.Text) Or _
           XFB_ITEM Then
            SubSaldoCMTotal VLX_ITENS, False, DtpEntrega.Value
        End If
    End If

'Contabilizar Consumo
    If DatCrDestino.Recordset!cere_bl_ContrAlmoxarifado <> "S" Or XLT_DESTINO = XFT_CODALMOXARIFADO Then
        Call subContabilizaSaida(VFX_ITENS, XLL_CODSAIDA, DatCrDestino.Recordset!cere_cd_PCR, CboCrDestino.Text, ("NF" & TxtNNotaFiscal.Text), DtpEntrega.Value, "APL")
    End If


'VERIFICA SE CR DESTINO CONTROLA ESTOQUE
    If DatCrDestino.Recordset!cere_bl_ContrAlmoxarifado = "S" And XLT_DESTINO <> XFT_CODALMOXARIFADO Then

        'GRAVA A ENTRADA
        If XLT_SITUACAO = "I" Then
            'Abre o banco de Dados
            XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = -1"
            SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
            XLO_ENTRADA.AddNew
            'Os campos que só serão gravados uma vez podem ser colocados aqui
            XLO_ENTRADA!sama_nr_Ordem = XLL_CODSAIDA
            XLO_ENTRADA!cere_cd_PcrEntrada = XLT_DESTINO
            XLO_ENTRADA!cere_cd_PcrSaida = XFT_CODALMOXARIFADO
            XLO_ENTRADA!enma_cd_NaturezaDocumento = "5"
            XLO_ENTRADA!enma_tx_PossuiAF = "N"
            XLO_ENTRADA!enma_tx_FreteFob = "N"
            XLO_ENTRADA!enma_tx_AplicacaoDireta = "T"    'Transferência
        Else
            XGT_SQL = "SELECT * FROM EntradaMateriais WHERE sama_nr_Ordem =" & XLL_CODSAIDA
            SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
        End If
        XLO_ENTRADA!func_cd_operador = func_cd_operador
        XLO_ENTRADA!enma_dt_Emissao = XLD_MOVIMENTO
        XLO_ENTRADA!enma_dt_Entrada = XLD_MOVIMENTO
        XLO_ENTRADA!enma_vl_ValorMercadoria = XLF_VLSAIDA
        XLO_ENTRADA.Update
        XLL_CODENTRADA = XLO_ENTRADA!enma_nr_Ordem
        If XInserir = "I" Then
            XGT_SQL = "UPDATE EntradaMateriais SET " & _
                          "enma_nr_NotaFiscal='" & Format(XLL_CODENTRADA, "0000000/") & Format(XLD_MOVIMENTO, "YY") & "', " & _
                          "enma_nr_serie = 'U', " & _
                          "enma_nr_Requisicao = '" & XLT_NUMREQ & "' " & _
                      "WHERE enma_nr_Ordem = " & XLL_CODENTRADA
            Conexao.Execute XGT_SQL
        End If
        XLO_ENTRADA.Close
        Set XLO_ENTRADA = Nothing

       'GRAVA OS ITENS DE ENTRADA
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
                      XLL_CODENTRADA
        SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
        For XGI_INDICE = 0 To VLX_ITENSAPL.UpperBound(1)
            XLO_ITEM.Filter = "mate_cd_Reduzido=" & VLX_ITENSAPL(XGI_INDICE, 0)
            If XLO_ITEM.EOF Then
                XLO_ITEM.AddNew
                XLO_ITEM!enma_nr_Ordem = XLL_CODENTRADA
                XLO_ITEM!mate_cd_Reduzido = VLX_ITENSAPL(XGI_INDICE, 0)
                XLO_ITEM!iten_cd_Movestoque = FunPegaGuardaUltimo("E")
            End If
            XLO_ITEM!unfo_cd_UnidadeFornecimento = VLX_ITENSAPL(XGI_INDICE, 2)
            XLO_ITEM!iten_cd_NaturezaItem = VLX_ITENSAPL(XGI_INDICE, 1)
            XLO_ITEM!iten_vl_QuantItem = VLX_ITENSAPL(XGI_INDICE, 3)
            XLO_ITEM!iten_vl_Unitarioitem = VLX_ITENSAPL(XGI_INDICE, 4)
            XLO_ITEM!iten_vl_PercIPI = 0
            XLO_ITEM!iten_dt_Movimento = XLD_MOVIMENTO
            XLO_ITEM.Update
        Next
        XLO_ITEM.Close
        Set XLO_ITEM = Nothing
        'atualiza saldo e cm
        If XInserir = "I" Then
            If DtpEntrega.Value >= XFD_ULTENTRADA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
                If XFT_ESTOQUEENTRADA <> "7" Then
                    SubInclusaoSalCMEntrada XFT_ESTOQUEENTRADA, LblValMercadoria(0).Caption, _
                        IIf(ChkFrete.Value = 1, True, False), _
                        TxtVlFrete.Text, TxtVlFreteFob.Text, TxtVlSeguro.Text, _
                        TxtVlOutrasDespesas.Text, TxtVlDesconto.Text, LblValIpi.Caption, _
                        VFX_ITENS, DatCrDestino.Recordset!cere_cd_PCR, DtpEntrega.Value
                Else
                    SubSaldoCMTotal VFX_ITENS, False, DtpEntrega.Value
                End If
            Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
                If XFD_DATENTRADA <> DtpEntrega.Value Or _
                   CDbl(XFF_VLENTRADA) <> CDbl(LblVlTotalNotaFiscal.Caption) Or _
                   CDbl(XFF_VLFRETEFOB) <> CDbl(TxtVlFreteFob.Text) Or _
                   XFB_ITEM Then
                    SubSaldoCMTotal VFX_ITENS, False, DtpEntrega.Value
                End If
            End If
        Else
            If XFD_DATENTRADA <> DtpEntrega.Value Or _
               CDbl(XFF_VLENTRADA) <> CDbl(LblVlTotalNotaFiscal.Caption) Or _
               CDbl(XFF_VLFRETEFOB) <> CDbl(TxtVlFreteFob.Text) Or _
               XFB_ITEM Then
                SubSaldoCMTotal VFX_ITENS, False, DtpEntrega.Value
            End If
        End If
        
    End If
End Sub

Public Sub subGravaAF(XLL_CODENTRADA As Long, _
                      VLX_ITENS As XArrayDB)
'PARAMETROS
    'XLL_CODENTRADA  => CODIGO DA ENTRADA
    'VLX_ITENS       => VETOR COM OS ITENS
'VARIAVEIS
    Dim XLT_LISTAAFS    As String       'LISTA DE AF´S SELECIONADAS
    Dim XLI_INDICEAF    As Integer
    Dim XLF_QTSOLICI    As Double
    Dim XLF_QTRECEBI    As Double
    Dim XLF_SALDOATU    As Double
    Dim XLF_QTATENDI    As Double
    Dim XLF_RECEBAF     As Double
    Dim XLF_RECEBAF2    As Double
    Dim TOT_XLF_RECEBAF As Double
    Dim XLT_CRITERIO    As String
    Dim XLO_ENTRDAF     As ADODB.Recordset  'QUERY DE RELACIONAMENTO ENTRE ENTRADA E AF´S
    Dim XLO_RECEBAF     As ADODB.Recordset  'QUERY DE RECEBIMENTO DE AF´S
    Dim XLO_SALDOAF     As ADODB.Recordset  'QUERY DE SALDO DOS ITENS
    Dim XLO_VALORRECEB  As ADODB.Recordset  'Armazena o total recebido de um material para uma AF - Larissa 01/06/09
       
    'CRIA LISTA DAS AF´S SELECIONADAS
    For XGI_INDICE = 0 To LstAfSelecionadas.ListCount - 1
        LstAfSelecionadas.ListIndex = XGI_INDICE
        XLT_LISTAAFS = XLT_LISTAAFS & LstAfSelecionadas.Text
        If XGI_INDICE < (LstAfSelecionadas.ListCount - 1) Then
            XLT_LISTAAFS = XLT_LISTAAFS & ", "
        End If
    Next
    
    'ATUALIZA RELACIONAMENTOS ENTRE ENTRADA E AF´S
    XGT_SQL = "SELECT * FROM EntradaMateriaisAF WHERE enma_nr_Ordem=" & XLL_CODENTRADA
    SubQOpenRecordset XLO_ENTRDAF, XGT_SQL, Dinamico
    For XGI_INDICE = 0 To LstAfSelecionadas.ListCount - 1
        LstAfSelecionadas.ListIndex = XGI_INDICE
        XGT_SQL = "aufo_cd_Codigo=" & LstAfSelecionadas.Text
        XLO_ENTRDAF.Filter = XGT_SQL
        If XLO_ENTRDAF.EOF Then
            XLO_ENTRDAF.AddNew
            XLO_ENTRDAF!aufo_cd_Codigo = LstAfSelecionadas.Text
            XLO_ENTRDAF!enma_nr_Ordem = XLL_CODENTRADA
            XLO_ENTRDAF.Update
        End If
        XGT_SQL = "DELETE FROM RecebimentosAF WHERE aufo_cd_Codigo =" & _
                  LstAfSelecionadas.Text & " AND reaf_tx_NotaFiscal = '" & TxtNNotaFiscal.Text & _
                  "/" & TxtSerie.Text & "'"
        Conexao.Execute XGT_SQL
    Next
        
    'SELECIONA SALDO A RECEBER
    XGT_SQL = "SELECT * FROM ConsESTSaldoComparativo WHERE aufo_cd_Codigo in (" & _
              XLT_LISTAAFS & ") ORDER BY mate_cd_Reduzido, fabr_cd_Codigo, " & _
              "unfo_cd_UnidadeFornecimento, itaf_vl_Valor, aufo_cd_Codigo, " & _
              "pedi_cd_Pedido, soli_cd_codigo "
    SubQOpenRecordset XLO_SALDOAF, XGT_SQL, Estatico
    
    'SELECIONA RECEBIMENTOS AF´S
    XGT_SQL = "SELECT * FROM RecebimentosAF WHERE aufo_cd_Codigo in (" & _
              XLT_LISTAAFS & ") ORDER BY aufo_cd_Codigo, mate_cd_Reduzido, " & _
              "pedi_cd_Pedido, soli_cd_codigo, reaf_tx_NotaFiscal"
    SubQOpenRecordset XLO_RECEBAF, XGT_SQL, Dinamico

    'ORDENA VETOR DE MATERIAIS
    VLX_ITENS.QuickSort VLX_ITENS.LowerBound(1), VLX_ITENS.UpperBound(1), _
                        9, XORDER_ASCEND, XTYPE_LONG, _
                        7, XORDER_ASCEND, XTYPE_LONG, _
                        3, XORDER_ASCEND, XTYPE_STRING, _
                        5, XORDER_ASCEND, XTYPE_DOUBLE, _
                        15, XORDER_ASCEND, XTYPE_STRING
                        
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        If VLX_ITENS(XGI_INDICE, 10) <> "E" Then
            XLT_LISTAAFS = VLX_ITENS(XGI_INDICE, 15)
            If FunNulo(XLT_LISTAAFS) <> "" Then
                'para mais de uma af
                For XLI_INDICEAF = 0 To LstAfSelecionadas.ListCount - 1
                    LstAfSelecionadas.ListIndex = XLI_INDICEAF
                    If InStr(XLT_LISTAAFS, LstAfSelecionadas.Text) <> 0 Then
                        XLO_SALDOAF.Filter = "aufo_cd_Codigo= " & LstAfSelecionadas.Text & _
                                             " AND mate_cd_reduzido = " & VLX_ITENS(XGI_INDICE, 9) & _
                                             " AND fabr_cd_Codigo = " & IIf(FunNuloVal(VLX_ITENS(XGI_INDICE, 7)) = 0 Or VLX_ITENS(XGI_INDICE, 7) = 0, _
                                             "Null", VLX_ITENS(XGI_INDICE, 7)) & " AND SaldoReceber <> 0"
                        If Not XLO_SALDOAF.EOF Then
                            If VLX_ITENS(XGI_INDICE, 3) = XLO_SALDOAF("unfo_cd_UnidadeFornecimento") Then
                                XLF_QTRECEBI = VLX_ITENS(XGI_INDICE, 4)
                            Else
                                XLF_QTRECEBI = FunConverteUnForn(VLX_ITENS(XGI_INDICE, 9), _
                                                                 VLX_ITENS(XGI_INDICE, 4), _
                                                                 VLX_ITENS(XGI_INDICE, 3), _
                                                                 XLO_SALDOAF!unfo_cd_UnidadeFornecimento)
                            End If
                            
                        'Início - Larissa, 01/06/09
                            XGT_SQL = "SELECT SUM(reaf_vl_Quantidade) AS reaf_vl_Quantidade FROM RecebimentosAF WHERE aufo_cd_Codigo = " & _
                                      LstAfSelecionadas.Text & " AND mate_cd_Reduzido = " & VLX_ITENS(XGI_INDICE, 9)
                            SubQOpenRecordset XLO_VALORRECEB, XGT_SQL, Estatico
                            
                            XLF_QTSOLICI = XLO_SALDOAF!itaf_vl_Quantidade - FunNuloVal(XLO_VALORRECEB!reaf_vl_quantidade)
                            
                            If XLF_QTSOLICI = XLF_QTRECEBI Then
                                XLF_QTATENDI = XLF_QTSOLICI
                            ElseIf XLF_QTSOLICI > XLF_QTRECEBI Then
                                XLF_QTATENDI = XLF_QTRECEBI
                            ElseIf XLF_QTSOLICI < XLF_QTRECEBI Then
                                XLF_QTATENDI = XLF_QTSOLICI
                            End If
                            
                            XLF_QTRECEBI = FormatNumber(XLF_QTRECEBI, 2) - FormatNumber(XLF_QTATENDI, 2)
                            
                            XLO_VALORRECEB.Close
                        'Fim - Larissa, 01/06/09
                            
                            XGT_SQL = "aufo_cd_Codigo=" & XLO_SALDOAF!aufo_cd_Codigo & _
                                      " AND mate_cd_Reduzido= " & XLO_SALDOAF!mate_cd_Reduzido & _
                                      " AND pedi_cd_Pedido = " & XLO_SALDOAF!pedi_cd_Pedido & _
                                      " AND soli_cd_Codigo = " & XLO_SALDOAF!soli_cd_codigo & _
                                      " AND reaf_tx_NotaFiscal= '" & TxtNNotaFiscal.Text & _
                                      "/" & TxtSerie.Text & "'"
                            XLO_RECEBAF.Filter = XGT_SQL
                            
                            If XLO_RECEBAF.EOF Then
                                XLO_RECEBAF.AddNew
                                XLO_RECEBAF!aufo_cd_Codigo = XLO_SALDOAF!aufo_cd_Codigo
                                XLO_RECEBAF!mate_cd_Reduzido = XLO_SALDOAF!mate_cd_Reduzido
                                XLO_RECEBAF!pedi_cd_Pedido = XLO_SALDOAF!pedi_cd_Pedido
                                XLO_RECEBAF!soli_cd_codigo = XLO_SALDOAF!soli_cd_codigo
                            End If
                            XLO_RECEBAF!reaf_tx_NotaFiscal = TxtNNotaFiscal.Text & _
                                                                       "/" & TxtSerie.Text
                            XLO_RECEBAF!reaf_dt_Recebimento = DtpEntrega.Value
                            XLO_RECEBAF!reaf_vl_quantidade = FormatNumber(XLF_QTATENDI, 2)
                            VLX_ITENS(XGI_INDICE, 4) = FormatNumber(VLX_ITENS(XGI_INDICE, 4), 2) - FormatNumber(XLF_QTATENDI, 2)
                            XLO_RECEBAF.Update
                            XLO_SALDOAF.Close
                            XLO_SALDOAF.Open
                        End If
                    End If
                Next
            End If
        End If
    Next
        
    'VERIFICA SE ALGUM MATERIA TEVE SOBRA
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        If VLX_ITENS(XGI_INDICE, 10) <> "E" Then
            If VLX_ITENS(XGI_INDICE, 4) > 0 Then
                XGT_SQL = "mate_cd_reduzido = " & VLX_ITENS(XGI_INDICE, 9) & _
                          " AND SaldoReceber <> 0"
                          '" AND fabr_cd_Codigo = " & IIf(funNuloVal(VLX_ITENS(XGI_INDICE, 7)) = 0 _
                          Or VLX_ITENS(XGI_INDICE, 7) = 0, "Null", VLX_ITENS(XGI_INDICE, 7))
                XLO_SALDOAF.Filter = XGT_SQL
                If Not XLO_SALDOAF.EOF Then
                    If VLX_ITENS(XGI_INDICE, 3) = XLO_SALDOAF("unfo_cd_UnidadeFornecimento") Then
                        XLF_QTRECEBI = VLX_ITENS(XGI_INDICE, 4)
                    Else
                        XLF_QTRECEBI = FunConverteUnForn(VLX_ITENS(XGI_INDICE, 9), _
                                                         VLX_ITENS(XGI_INDICE, 4), _
                                                         VLX_ITENS(XGI_INDICE, 3), _
                                                         XLO_SALDOAF!unfo_cd_UnidadeFornecimento)
                    End If
                    XLF_QTSOLICI = FormatNumber(XLO_SALDOAF!SaldoReceber, 2) '25/03/09 - Patrícia. Anterior:XLF_QTSOLICI = XLO_SALDOAF!SaldoReceber
                    If XLF_QTSOLICI = XLF_QTRECEBI Then
                        XLF_QTATENDI = XLF_QTSOLICI
                    ElseIf XLF_QTSOLICI > XLF_QTRECEBI Then
                        XLF_QTATENDI = XLF_QTRECEBI
                    ElseIf XLF_QTSOLICI < XLF_QTRECEBI Then
                        XLF_QTATENDI = XLF_QTSOLICI
                    End If
                    XGT_SQL = "aufo_cd_Codigo=" & XLO_SALDOAF!aufo_cd_Codigo & _
                              " AND mate_cd_Reduzido= " & XLO_SALDOAF!mate_cd_Reduzido & _
                              " AND pedi_cd_Pedido = " & XLO_SALDOAF!pedi_cd_Pedido & _
                              " AND soli_cd_Codigo = " & XLO_SALDOAF!soli_cd_codigo & _
                              " AND reaf_tx_NotaFiscal= '" & TxtNNotaFiscal.Text & _
                              "/" & TxtSerie.Text & "'"
                    XLO_RECEBAF.Filter = XGT_SQL
                    If XLO_RECEBAF.EOF Then
                        XLO_RECEBAF.AddNew
                        XLO_RECEBAF!aufo_cd_Codigo = XLO_SALDOAF!aufo_cd_Codigo
                        XLO_RECEBAF!mate_cd_Reduzido = XLO_SALDOAF!mate_cd_Reduzido
                        XLO_RECEBAF!pedi_cd_Pedido = XLO_SALDOAF!pedi_cd_Pedido
                        XLO_RECEBAF!soli_cd_codigo = XLO_SALDOAF!soli_cd_codigo 'inserido em 25/03/09 -Patrícia
                    End If
                    XLO_RECEBAF!reaf_tx_NotaFiscal = TxtNNotaFiscal.Text & _
                                                               "/" & TxtSerie.Text
                    XLO_RECEBAF!reaf_dt_Recebimento = DtpEntrega.Value
                    If XLO_RECEBAF!reaf_vl_quantidade = 0 Then
                        XLO_RECEBAF!reaf_vl_quantidade = FormatNumber(XLF_QTATENDI, 2)
                    Else
                        XLF_RECEBAF = FormatNumber(XLO_RECEBAF!reaf_vl_quantidade, 2)
                        XLF_RECEBAF2 = FormatNumber(XLF_QTATENDI, 2)
                        TOT_XLF_RECEBAF = XLF_RECEBAF + XLF_RECEBAF2
                        XLO_RECEBAF!reaf_vl_quantidade = TOT_XLF_RECEBAF
                    End If
                    VLX_ITENS(XGI_INDICE, 4) = FormatNumber(VLX_ITENS(XGI_INDICE, 4), 2) - FormatNumber(XLF_QTATENDI, 2) '25/03/09 - Patrícia. Anterior: VLX_ITENS(XGI_INDICE, 4) = VLX_ITENS(XGI_INDICE, 4) - XLF_QTATENDI
                    XLO_RECEBAF.Update
                End If
            End If
        End If
    Next
    XLO_SALDOAF.Close
    Set XLO_SALDOAF = Nothing
    XLO_RECEBAF.Close
    Set XLO_RECEBAF = Nothing
    
    'FECHA AF´S CONCLUIDAS
    For XGI_INDICE = 0 To LstAfSelecionadas.ListCount - 1
        LstAfSelecionadas.ListIndex = XGI_INDICE
        XGT_SQL = "SELECT COUNT(*) AS AfAtendida FROM ConsESTItensAF WHERE aufo_cd_Codigo =" & _
                  LstAfSelecionadas.Text & _
                  " AND SaldoReceber > 0"
        SubQOpenRecordset XLO_SALDOAF, XGT_SQL, Estatico
        If XLO_SALDOAF!AfAtendida = 0 Then
            XGT_SQL = "UPDATE AutorizacoesFornecimentos " & _
                      "SET AutorizacoesFornecimentos.aufo_dt_Fechamento =" & _
                      FunNuloData(DtpEntrega.Value, NomeSgbd) & _
                      " WHERE aufo_cd_Codigo=" & LstAfSelecionadas.Text
            Conexao.Execute XGT_SQL
        End If
        XLO_SALDOAF.Close
    Next
End Sub

Public Sub subAlimentaCondPagAf()
    'variaveis locais
    Dim XLT_LISTAAF     As String           'Lista de AF selecionadas
    Dim XLO_CONDPAGAF   As ADODB.Recordset  'CONSULTA
    Dim XLT_CODPARCELA  As String           'Cod PARCELA AF
    Dim XLB_CONDPAGAF   As Boolean          'Verifica se PARCELAja esta cadastrado
    Dim XLL_INDICEGRID  As Long             'Indice de Busca do Vetor e Grid
    Dim XLB_PARCUNICA   As Boolean          'SE PARCELA UNICA
    
    Screen.MousePointer = vbHourglass
    
    '1º Passo - Seleciona a AF
    LstAfSelecionadas.ListIndex = 0
    XLT_LISTAAF = XLT_LISTAAF & LstAfSelecionadas.Text
        
    '2º Passo - Montar query para seleção dos itens
    XGT_SQL = "SELECT cpaf.* FROM CondPagamentosAF cpaf  " & _
    "INNER JOIN autorizacoesfornecimentos aufo ON cpaf.aufo_cd_codigo = aufo.aufo_cd_codigo  " & _
    "INNER JOIN centroresultados cere ON cere.cere_cd_pcr = aufo.cere_cd_pcr " & _
    "WHERE cere.empr_cd_empresa = " & CStr(PCodEmpresa) & " AND aufo.aufo_cd_codigo = " & XLT_LISTAAF
                
    '3º Passo - Abre query
    SubQOpenRecordset XLO_CONDPAGAF, XGT_SQL, Estatico
        
    '4º Passo - Alimentar grid
    If XLO_CONDPAGAF.RecordCount > 0 Then
        VFX_CONDPAGAMENTO.ReDim 0, 0, 0, TDBGrid2.Columns.Count
        VFX_CONDPAGAMENTO.Clear
        XLO_CONDPAGAF.MoveLast
        If XLO_CONDPAGAF.RecordCount = 1 Then
            XLB_PARCUNICA = True
        Else
            XLB_PARCUNICA = False
        End If
        XLO_CONDPAGAF.MoveFirst
        Do While Not XLO_CONDPAGAF.EOF
            '5º Passo - Verifica se parcela ja esta cadastrada
            If XLB_PARCUNICA Then
                XLT_CODPARCELA = "U"
            Else
                XLT_CODPARCELA = Chr(FunNulo(XLO_CONDPAGAF!cpaf_cd_Parcela) + 64)
            End If
            If VFX_CONDPAGAMENTO(0, 0) = Empty Then
                XLB_CONDPAGAF = False
            Else
                XLB_CONDPAGAF = False
                For XGI_INDICE = 0 To VFX_CONDPAGAMENTO.UpperBound(1)
                    If VFX_CONDPAGAMENTO(XGI_INDICE, 0) = XLT_CODPARCELA Then
                        XLB_CONDPAGAF = True
                        XLL_INDICEGRID = XGI_INDICE
                        Exit For
                    End If
                Next
            End If
            '6º Passo - Inclusão ou alteração dos itens cadastrados
            If Not XLB_CONDPAGAF Then
                If VFX_CONDPAGAMENTO(0, 0) = Empty Then
                    XLL_INDICEGRID = 0
                Else
                    VFX_CONDPAGAMENTO.Insert 1, VFX_CONDPAGAMENTO.UpperBound(1) + 1
                    XLL_INDICEGRID = VFX_CONDPAGAMENTO.UpperBound(1)
                End If
                
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 0) = XLT_CODPARCELA
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 1) = FunCodParcela(XLT_CODPARCELA, IIf(XLB_PARCUNICA, "U", "N"))
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 2) = FunNulo(XLO_CONDPAGAF.Fields("cpaf_dt_Vencimento").Value)
                'Larissa 06/01/09 - Alteração da fórmula usada para exibir o valor da mercadoria
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 3) = FunFormtCasaDesc(FunNuloVal(XLO_CONDPAGAF!cpaf_vl_ValorParcela), 2) ' Alteração em 10/02/09 - Patrícia. Anterior:VFX_CONDPAGAMENTO(XLL_INDICEGRID, 3) = FunFormtCasaDesc(FunNuloVal(LblValMercadoria(0)), 2)
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 4) = IIf(XLB_PARCUNICA, "U", "N")
                VFX_CONDPAGAMENTO(XLL_INDICEGRID, 5) = ""
            End If
            XLO_CONDPAGAF.MoveNext
        Loop
        TDBGrid2.ReBind
        XLO_CONDPAGAF.Close
        Set XLO_CONDPAGAF = Nothing
        If XLB_PARCUNICA Then
            CmdInserirCondPag.Enabled = False
        End If
    End If

    Screen.MousePointer = vbDefault
    
End Sub

'GRAVA NOTA DE FRETE FOB
Public Sub subGravaFreteFob()
'VARIAVEIS
    Dim XLO_FRETEFOB As ADODB.Recordset

    XGT_SQL = "SELECT * FROM FretesFob WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
    SubQOpenRecordset XLO_FRETEFOB, XGT_SQL, Dinamico
    
    If XLO_FRETEFOB.EOF Then
        XLO_FRETEFOB.AddNew
        XLO_FRETEFOB!enma_nr_Ordem = XFL_CODIGOENTRADA
    Else
    End If
    XLO_FRETEFOB!tido_cd_tipodoc = FunNulo(DatTipDocFob.Recordset!tido_cd_tipodoc)
    XLO_FRETEFOB!focl_cd_FornCli = FunNulo(DatFornServico.Recordset!focl_cd_FornCli)
    XLO_FRETEFOB!frfo_nr_NotaFiscal = IIf(FunNulo(TxtNotaFob.Text) <> "", TxtNotaFob.Text, _
                  Format(Chave, "0000000") & "/" & Format(Date, "YY"))
    XLO_FRETEFOB!frfo_nr_Serie = IIf(FunNulo(TxtSerieFob.Text) <> "", FunNulo(TxtSerieFob.Text), _
                  "FOB")
    XLO_FRETEFOB!frfo_dt_Emissao = DtpEmissaoFob.Value
    XLO_FRETEFOB!frfo_vl_Frete = FunNuloVal(TxtVlFreteFob.Text)
    XLO_FRETEFOB!frfo_vl_BaseIcms = FunNuloVal(TxtVlBaseIcmsFob.Text)
    XLO_FRETEFOB!frfo_vl_Icms = FunNuloVal(TxtPercIcmsFob.Text)
    If VFX_CONDPAGFOB(0, 0) = Empty Then
        XLO_FRETEFOB!frfo_tx_Situacao = "P"
    Else
        XLO_FRETEFOB!frfo_tx_Situacao = IIf(OptNFreteFob.Value, "N", "P")
    End If
    XLO_FRETEFOB.Update
    
    XLO_FRETEFOB.Close
    Set XLO_FRETEFOB = Nothing

    'condições de Pagamento Frete Fob
    subGravaCondPagFob
End Sub


Public Sub SubAlimentaAF()
'VARIAVEIS
    Dim XLO_AF As ADODB.Recordset    'CONSULTA
    
    Screen.MousePointer = vbHourglass
'SELECIONA INFORMAÇÕES DA AF
    LstAfSelecionadas.ListIndex = 0
    XGT_SQL = "SELECT aufo.* FROM AutorizacoesFornecimentos aufo " & _
    "INNER JOIN centroresultados cere ON cere.cere_cd_pcr = aufo.cere_cd_pcr " & _
    "WHERE aufo.aufo_cd_Codigo = " & LstAfSelecionadas.Text & " AND " & _
    "cere.empr_cd_empresa = " & CStr(PCodEmpresa)

'Abre query
    SubQOpenRecordset XLO_AF, XGT_SQL, Estatico
    If XLO_AF.RecordCount > 0 Then
        TxtVlFrete.Text = FunFormtCasaDesc(XLO_AF!aufo_vl_Frete, 2)
        TxtVlSeguro.Text = FunFormtCasaDesc(XLO_AF!aufo_vl_Seguro, 2)
        TxtVlOutrasDespesas.Text = FunFormtCasaDesc(XLO_AF!aufo_vl_Outros, 2)
        TxtVlDesconto.Text = FunFormtCasaDesc(XLO_AF!aufo_vl_Desconto, 2)
        subAtualizaTotal
    End If
    
    XLO_AF.Close
    Set XLO_AF = Nothing
    
    Screen.MousePointer = vbDefault
End Sub

'DETERMINA O NÚMERO DE CONTAS CONTÁBEIS RELACIONADAS COM OS MATERIAIS DE UMA NOTA PARA
'DEFINIR SE VAI HAVER DISTRIBUIÇÃO NO FINANCEIRO OU NÃO
Public Function FunNContasANT()

'VARIAVEIS
    Dim XLO_CONTAS      As ADODB.Recordset    'CONSULTA
    Dim XLI_NCONTAS     As Integer
    Dim XLT_CONTAS      As String
    Dim XLO_CATEGORIAS  As ADODB.Recordset    'CONSULTA
    Dim XLT_CATMATERIAL As String
    Dim XLL_CATMATERIAL As Long
    Dim XLT_CATLISTA    As String
    Dim XLI_CATPOSICAO  As Integer
        
'SELECIONA O TAMANHO DO CODIGO ESTRUTURADO DA CATEGORIA
    XLI_CATPOSICAO = 0
    For XGI_INDICE = 1 To XGI_PCATEGORIANVFINANCEIRO
        XLI_CATPOSICAO = XLI_CATPOSICAO + 1
        XLI_CATPOSICAO = InStr(XLI_CATPOSICAO, pCategoriaMascara, ".")
        XLT_CATMATERIAL = Left(pCategoriaMascara, XLI_CATPOSICAO)
    Next
    XLI_CATPOSICAO = Len(XLT_CATMATERIAL)
    
'seleciona a lista de categorias
    XGT_SQL = "SELECT * FROM ConsGenCategorias WHERE " & _
              "empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_CATEGORIAS, XGT_SQL, Estatico
    XLT_CATLISTA = "("
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XLO_CATEGORIAS.Filter = "cate_cd_Categoria = " & VFX_ITENS(XGI_INDICE, 13)
        XLT_CATMATERIAL = Left(XLO_CATEGORIAS!cate_cd_estruturado, XLI_CATPOSICAO)
        If InStr(1, XLT_CATLISTA, XLT_CATMATERIAL) = 0 Then
            XLT_CATLISTA = XLT_CATLISTA & "'" & XLT_CATMATERIAL & "',"
        End If
    Next
    XLT_CATLISTA = Left(XLT_CATLISTA, Len(XLT_CATLISTA) - 1) & ")"
    XLO_CATEGORIAS.Close
    Set XLO_CATEGORIAS = Nothing
    
'verifica quantas contas existem
    XGT_SQL = "SELECT * FROM ConsGenCategorias WHERE " & _
              "empr_cd_empresa = " & PCodEmpresa & " AND LEFT(cate_cd_estruturado, " & _
              XLI_CATPOSICAO & ") in " & XLT_CATLISTA & _
              " AND cate_cd_UltNivel = " & XGI_PCATEGORIANVFINANCEIRO & _
              " ORDER BY cate_cd_estruturado"
    SubQOpenRecordset XLO_CATEGORIAS, XGT_SQL, Estatico
    XLI_NCONTAS = 0
    If Not XLO_CATEGORIAS.EOF Then
        XLO_CATEGORIAS.MoveFirst
        XLT_CONTAS = "("
        Do While Not XLO_CATEGORIAS.EOF
            If FunNulo(XLO_CATEGORIAS!ctpl_cd_ContaEstoque) <> "" Then
                If InStr(1, FunNulo(XLO_CATEGORIAS!ctpl_cd_ContaEstoque), XLT_CONTAS) = 0 Then
                    XLT_CONTAS = XLT_CONTAS & FunNulo(XLO_CATEGORIAS!ctpl_cd_ContaEstoque) & ","
                    XLI_NCONTAS = XLI_NCONTAS + 1
                End If
            End If
            XLO_CATEGORIAS.MoveNext
        Loop
    End If
    XLO_CATEGORIAS.Close
    Set XLO_CATEGORIAS = Nothing
    
    If XLI_NCONTAS = 0 Or XLI_NCONTAS = 1 Then
        FunNContas = 1
    Else
        FunNContas = XLI_NCONTAS
    End If
End Function
'DETERMINA O NÚMERO DE CONTAS CONTÁBEIS RELACIONADAS COM OS MATERIAIS DE UMA NOTA PARA
'DEFINIR SE VAI HAVER DISTRIBUIÇÃO NO FINANCEIRO OU NÃO
Public Function FunNContas()

'VARIAVEIS
    Dim VLX_CONTCAT     As New XArrayDB
    Dim XLT_CONTA       As String
    Dim XLB_ACHOU       As Boolean
    Dim XLL_NCONTAS     As Long
    Dim XLI_X           As Integer
        
'SELECIONA O TAMANHO DO CODIGO ESTRUTURADO DA CATEGORIA
    VLX_CONTCAT.ReDim 0, 0, 0, 1
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XLT_CONTA = funContCat(CLng(VFX_ITENS(XGI_INDICE, 13)))
        
        If XLT_CONTA = -1 Then
            FunNContas = -1
            Exit Function
        End If
        
        If XLT_CONTA <> "" Then
            If VLX_CONTCAT(0, 0) = Empty Then
                VLX_CONTCAT(0, 0) = XLT_CONTA
            Else
                XLB_ACHOU = False
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    If XLT_CONTA = VLX_CONTCAT(XLI_X, 0) Then
                        XLB_ACHOU = True
                        Exit For
                    End If
                Next
                If Not XLB_ACHOU Then
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    VLX_CONTCAT(VLX_CONTCAT.UpperBound(1), 0) = XLT_CONTA
                End If
            End If
        End If
    Next
    
    XLL_NCONTAS = VLX_CONTCAT.UpperBound(1) + 1
    
    If XLL_NCONTAS = 0 Or XLL_NCONTAS = 1 Then
        FunNContas = 1
    Else
        FunNContas = XLL_NCONTAS
    End If
End Function
'SELECIONA O BANCO DO FORNECEDOR
Public Function FunBancoFornecedor(XLL_CODFORNECEDOR As Long) As String
'VARIAVEIS
    Dim XLO_BANCOFORNECEDOR As ADODB.Recordset
    Dim XLT_SQL             As String
    
'ABRE CONSULTA
    XLT_SQL = "SELECT * FROM BancoFornecedor WHERE focl_cd_forncli=" & _
              XLL_CODFORNECEDOR & " AND bafo_tx_padrao='S'"
    SubQOpenRecordset XLO_BANCOFORNECEDOR, XLT_SQL, Estatico
    
'SELECIONA BANCO
    If Not XLO_BANCOFORNECEDOR.EOF Then
        FunBancoFornecedor = FunNulo(XLO_BANCOFORNECEDOR.Fields("bafo_cd_codigo"))
    Else
        FunBancoFornecedor = ""
    End If
    XLO_BANCOFORNECEDOR.Close
End Function

'RETORNA COM A CONTA CORRENTE DA EMPRESA
Public Function FunContCorrEmpr() As String
'VARIAVEIS
    Dim XLO_EMPRESA     As ADODB.Recordset  'CONSULTA
    
'ABRE CONSULTA
    XGT_SQL = "SELECT * FROM empresas WHERE empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_EMPRESA, XGT_SQL, Estatico
    
'RETORNA VALOR
    FunContCorrEmpr = FunNulo(XLO_EMPRESA.Fields("empr_cd_codcontacorrente"))
    XLO_EMPRESA.Close
End Function

'RERTORNA SE NOTA FISCAL TEM DUPLICATAS
Public Function FunDuplicata(XLL_CODFATURA As Long, _
                             XLT_CODDUPL As String) As Long
'VARIAVEIS
    Dim XLO_DUPLICATA   As ADODB.Recordset    'CONSULTA
    Dim XLT_NFATURA     As String             '

'ABRE CONSULTA
    XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & XLL_CODFATURA
    SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico
    If Not XLO_DUPLICATA.EOF Then
        XLT_NFATURA = FunNulo(XLO_DUPLICATA!nofi_nr_fatura)
        XLO_DUPLICATA.Close
        XGT_SQL = "SELECT * FROM duplicatas WHERE dupl_nr_fatura = " & _
                  XLT_NFATURA & " AND dupl_nr_duplicata='" & XLT_CODDUPL & "'"
        SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico
        If Not XLO_DUPLICATA.EOF Then
            FunDuplicata = XLO_DUPLICATA!dupl_cd_Duplicata
        Else
            FunDuplicata = 0
        End If
        XLO_DUPLICATA.Close
    Else
        FunDuplicata = 0
        XLO_DUPLICATA.Close
    End If
    Set XLO_DUPLICATA = Nothing
    
End Function

'RETORNA SE NOTA FISCAL TEM OU NÃO DESCONTO ACRECIMO
Public Function FunDescAcres(XLL_CODFATURAS As Long) As Boolean
'VARIAVEIS
    Dim XLO_DUPLICATA As ADODB.Recordset    'CONSULTA
    
'ABRE CONSULTA
    XGT_SQL = "SELECT COUNT(*) ExisteDescAcres FROM DuplDescAcresc WHERE dupl_cd_duplicata=" & _
              XLL_CODFATURAS
    SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico
    
'RETORNA VALOR
    If XLO_DUPLICATA.Fields("ExisteDescAcres") <> 0 Then
        MsgBox "Esta Parcela possui Desconto/Acrescimo, Favor Verificar com Financeiro", vbCritical, "ATENÇÃO"
        FunDescAcres = True
    Else
        FunDescAcres = False
    End If
    XLO_DUPLICATA.Close
    Set XLO_DUPLICATA = Nothing
    
End Function

'RETORNA SE DUPLICATA ESTA OU NÃO REALIZADA
Public Function FunDuplRealizada(XLL_CODFATURA As Long) As Boolean
'VARIAVEIS
    Dim XLO_DUPLICATA As ADODB.Recordset    'CONSULTA
    
'ABRE CONSULTA
    XGT_SQL = "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata=" & XLL_CODFATURA
    SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico
    If Not XLO_DUPLICATA.EOF Then
        If XLO_DUPLICATA.Fields("dupl_tx_status") = "R" Then
            MsgBox "Parcela já Paga, Favor entrar em Contato com o Financeiro", _
                vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            FunDuplRealizada = True
        Else
            FunDuplRealizada = False
        End If
    Else
        FunDuplRealizada = False
    End If
    XLO_DUPLICATA.Close
    Set XLO_DUPLICATA = Nothing
    
End Function

'GRAVA OS ITENS DE CONSIGNAÇÃO NA TABELA DE CONSIGNAÇÃO
Public Sub SubGravaConsignacao(XLL_CODENTRADA As Long, XLL_FORNECEDOR As Long)
'PARAMETROS
    'XLL_CODENTRADA => CODIGO DA ENTRADA DE MATERIAL
    'XLL_FORNECEDOR => CODIGO DO FORNECEDOR
    
'VARIAVEIS
    Dim XLO_ENTRADA     As ADODB.Recordset  'QUERY CONTENDO INFORMAÇÕES SOBRE A ENTRADA
    Dim XLO_CONSIGNACAO As ADODB.Recordset  'QUERY DE CONSIGNAÇÃO
    Dim XLT_SQL         As String           'ARMAZENA STRING DE QUERIES
    Dim XLF_QUANTIDADE  As Double           'QUANTIDADE NA UNIDADE DE CONTROLE
    Dim XLF_FATOR       As Double           'FATOR DE CONVERSÃO
    Dim XLF_VALOR       As Double           'VALOR UNITÁRIO
    
'ABERTURA DE CONSULTA
    XLT_SQL = "SELECT * FROM EntradaMateriais, ItensEntrada WHERE EntradaMateriais.enma_nr_Ordem = " & _
              "ItensEntrada.enma_nr_Ordem AND EntradaMateriais.enma_nr_Ordem = " & _
              XLL_CODENTRADA
    SubQOpenRecordset XLO_ENTRADA, XLT_SQL, Estatico
    
    XLT_SQL = "SELECT * FROM Consignacoes WHERE enma_nr_Ordem=" & XLL_CODENTRADA & _
              " AND focl_cd_FornCli=" & XLL_FORNECEDOR
    SubQOpenRecordset XLO_CONSIGNACAO, XLT_SQL, Dinamico
'GRAVAÇÃO
    Do While Not XLO_ENTRADA.EOF
        XLF_QUANTIDADE = FunConverteUnContrPadrao(XLO_ENTRADA!mate_cd_Reduzido, _
                                                  XLO_ENTRADA!unfo_cd_UnidadeFornecimento, _
                                                  XLO_ENTRADA!iten_vl_QuantItem)
        XLF_FATOR = XLO_ENTRADA!iten_vl_QuantItem / XLF_QUANTIDADE
        XLF_VALOR = XLO_ENTRADA!iten_vl_Unitarioitem * XLF_FATOR
        XLO_CONSIGNACAO.Filter = "iten_cd_codigo = " & XLO_ENTRADA!iten_cd_Codigo
        If XLO_CONSIGNACAO.EOF Then
            'REGISTRO NOVO
            XLO_CONSIGNACAO.AddNew
            XLO_CONSIGNACAO!enma_nr_Ordem = XLL_CODENTRADA
            XLO_CONSIGNACAO!focl_cd_FornCli = XLL_FORNECEDOR
            XLO_CONSIGNACAO!iten_cd_Codigo = XLO_ENTRADA!iten_cd_Codigo
            XLO_CONSIGNACAO!mate_cd_Reduzido = XLO_ENTRADA!mate_cd_Reduzido
            XLO_CONSIGNACAO!cons_vl_QuantSaida = 0
            XLO_CONSIGNACAO!cons_vl_QuantFaturado = 0
            XLO_CONSIGNACAO!cons_bl_Concluido = "N"
        End If
        XLO_CONSIGNACAO!cons_vl_QuantEntrada = XLF_QUANTIDADE
        XLO_CONSIGNACAO!cons_vl_vlentrada = XLF_VALOR
        XLO_CONSIGNACAO!cons_dt_Remessa = DtpEntrega.Value
        XLO_CONSIGNACAO.Update
        XLO_ENTRADA.MoveNext
    Loop
    
    XLO_CONSIGNACAO.Close
    Set XLO_CONSIGNACAO = Nothing
    
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
End Sub

'ROTINA PARA GRAVAÇÃO DAS ENTRADA - CAPA
Public Sub SubGravaEntrada()
'VARIAVEIS
    Dim XLO_ENTRADA     As ADODB.Recordset

        
    If XInserir = "I" Then
        'Inclusao
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_ordem = -1"
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
        XLO_ENTRADA.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
        XLO_ENTRADA!focl_cd_FornCli = FunNulo(datFornecedor.Recordset!focl_cd_FornCli)
    Else
        'Alteração
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & XFL_CODIGOENTRADA
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
    End If

    'DADOS DA NOTA
    XLO_ENTRADA!enma_dt_Emissao = DtpEmissao.Value
    XLO_ENTRADA!enma_dt_Entrada = DtpEntrega.Value
    XLO_ENTRADA!tido_cd_tipodoc = FunNulo(DatTipoDocumento.Recordset!tido_cd_tipodoc)
    XLO_ENTRADA!naop_cd_NaturezaOperacao = FunNulo(DatNaturezaOperacao.Recordset!naop_cd_NaturezaOperacao)
    XLO_ENTRADA!cere_cd_PcrEntrada = XFT_CODALMOXARIFADO

    'VALORES
    XLO_ENTRADA!enma_vl_ValorMercadoria = CDbl(FunNuloVal(LblValMercadoria(0).Caption))
    XLO_ENTRADA!enma_vl_Frete = CDbl(FunNuloVal(TxtVlFrete.Text))
    XLO_ENTRADA!enma_vl_Seguro = CDbl(FunNuloVal(TxtVlSeguro.Text))
    XLO_ENTRADA!enma_vl_OutrasDespesas = CDbl(FunNuloVal(TxtVlOutrasDespesas.Text))
    XLO_ENTRADA!enma_vl_Desconto = CDbl(FunNuloVal(TxtVlDesconto.Text))
    XLO_ENTRADA!enma_vl_Ipi = CDbl(FunNuloVal(LblValIpi.Caption))
    XLO_ENTRADA!enma_vl_BaseIcms = CDbl(FunNuloVal(TxtVlBaseIcms.Text))
    XLO_ENTRADA!enma_vl_Icms = CDbl(FunNuloVal(TxtVlIcms.Text))
    XLO_ENTRADA!enma_cd_NaturezaDocumento = XFT_ESTOQUEENTRADA
    XLO_ENTRADA!func_cd_operador = func_cd_operador
    XLO_ENTRADA!enma_tx_PossuiAF = IIf(ChkNAf.Value = 1, "S", "N")
    XLO_ENTRADA!enma_tx_FreteFob = IIf(ChkFrete.Value = 1, "N", "S")
    If XFB_APLICACAODIRETA Then
        If DatCrDestino.Recordset!cere_bl_ContrAlmoxarifado = "S" Then
            XLO_ENTRADA!enma_tx_AplicacaoDireta = "T"
        Else
            XLO_ENTRADA!enma_tx_AplicacaoDireta = "C"
        End If
        XLO_ENTRADA!cere_cd_PcrSaida = DatCrDestino.Recordset!cere_cd_PCR
    Else
        If XFT_ESTOQUEENTRADA = "2" Then
            XLO_ENTRADA!cere_cd_PcrSaida = DatCrDestino.Recordset!cere_cd_PCR
        End If
        XLO_ENTRADA!enma_tx_AplicacaoDireta = "N"
    End If
    If XFT_ESTOQUEENTRADA = 1 Or XFT_ESTOQUEENTRADA = 7 Then
        If VFX_CONDPAGAMENTO(0, 0) = Empty And XGB_PQUALIFIN = True Then
            'XLO_ENTRADA!enma_tx_Situacao = "P"
            XLO_ENTRADA!enma_tx_Situacao = "N"
        Else
            XLO_ENTRADA!enma_tx_Situacao = IIf(OptNormal.Value, "N", "P")
        End If
    Else
        XLO_ENTRADA!enma_tx_Situacao = "N"
    End If
    XLO_ENTRADA.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODIGOENTRADA = XLO_ENTRADA!enma_nr_Ordem
        Chave = XFL_CODIGOENTRADA
    End If
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing

    'caso não tenha sido informado o numero da nota fiscal
    If FunNulo(TxtNNotaFiscal.Text) = "" Then
        TxtNNotaFiscal.Text = "A" & Format(XFL_CODIGOENTRADA, "0000000/") & _
                                    Format(DtpEntrega.Value, "YY")
    End If
    If FunNulo(TxtSerie.Text) = "" Then
        TxtSerie.Text = "U"
    End If
    XGT_SQL = "UPDATE EntradaMateriais SET enma_nr_NotaFiscal='" & TxtNNotaFiscal.Text & _
    "' ,enma_nr_serie = '" & TxtSerie.Text & "' WHERE enma_nr_Ordem=" & XFL_CODIGOENTRADA
    Conexao.Execute XGT_SQL
End Sub
