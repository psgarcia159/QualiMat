VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form TelaMatOrcados 
   Caption         =   "Tabela de Materiais Orçados"
   ClientHeight    =   4545
   ClientLeft      =   135
   ClientTop       =   1320
   ClientWidth     =   8880
   Icon            =   "TelaMatOrcados.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanImportacao 
      Height          =   810
      Left            =   1440
      TabIndex        =   20
      Top             =   720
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
   Begin Threed.SSPanel PanCustos 
      Height          =   1800
      Left            =   2040
      TabIndex        =   33
      Top             =   1080
      Visible         =   0   'False
      Width           =   5475
      _Version        =   65536
      _ExtentX        =   9657
      _ExtentY        =   3175
      _StockProps     =   15
      Caption         =   "  Exportação de Custos"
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
      Begin VB.CommandButton CmdRetExp 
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
         Left            =   4380
         TabIndex        =   41
         Top             =   1320
         Width           =   975
      End
      Begin VB.CommandButton CmdConfExp 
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
         Left            =   3315
         TabIndex        =   40
         Top             =   1335
         Width           =   975
      End
      Begin VB.Frame FraMesAno 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Período (Competência):"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   2925
         TabIndex        =   37
         Top             =   510
         Width           =   2445
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1020
            TabIndex        =   38
            Top             =   300
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "MM/yyyy"
            Format          =   55771139
            CurrentDate     =   37918
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Mês/Ano:"
            Height          =   195
            Left            =   120
            TabIndex        =   39
            Top             =   360
            Width           =   795
         End
      End
      Begin VB.Frame FraValores 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Indexador"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   345
         TabIndex        =   34
         Top             =   510
         Width           =   2415
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "TelaMatOrcados.frx":08CA
            Height          =   315
            Left            =   120
            TabIndex        =   35
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparIndexador 
            Height          =   315
            Left            =   1920
            TabIndex        =   36
            Top             =   240
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "TelaMatOrcados.frx":08E5
            Picture         =   "TelaMatOrcados.frx":0D37
         End
      End
      Begin MSAdodcLib.Adodc DatIndexador 
         Height          =   330
         Left            =   120
         Top             =   1365
         Visible         =   0   'False
         Width           =   2175
         _ExtentX        =   3836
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
         Caption         =   "DatIndedxador"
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
   Begin Threed.SSPanel PanTipo 
      Height          =   2850
      Left            =   750
      TabIndex        =   17
      Top             =   165
      Visible         =   0   'False
      Width           =   6945
      _Version        =   65536
      _ExtentX        =   12250
      _ExtentY        =   5027
      _StockProps     =   15
      Caption         =   " Cadastro de Material Orçado"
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
      Begin Threed.SSPanel PanGeral 
         Height          =   1335
         Left            =   210
         TabIndex        =   21
         Top             =   975
         Width           =   6615
         _Version        =   65536
         _ExtentX        =   11668
         _ExtentY        =   2355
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
         BevelOuter      =   0
         Begin VB.TextBox TxtUnidade 
            Height          =   315
            Left            =   4980
            MaxLength       =   5
            TabIndex        =   24
            Top             =   960
            Width           =   1560
         End
         Begin VB.TextBox TxtCusto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1560
            TabIndex        =   23
            Text            =   "TxtCusto"
            Top             =   540
            Width           =   1575
         End
         Begin VB.TextBox TxtVlQuantidadeItem 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   1560
            TabIndex        =   22
            Text            =   "TxtVlQuantidadeItem"
            Top             =   960
            Width           =   1575
         End
         Begin MSComCtl2.DTPicker DtpDtBase 
            Height          =   315
            Left            =   5340
            TabIndex        =   25
            Top             =   540
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Format          =   55771137
            CurrentDate     =   37391
         End
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "TelaMatOrcados.frx":0E49
            Height          =   330
            Left            =   2310
            TabIndex        =   26
            Top             =   0
            Width           =   4305
            _ExtentX        =   7594
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DescCombo"
            BoundColumn     =   "cate_cd_estruturado"
            Text            =   "CboCategorias"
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
         Begin MSMask.MaskEdBox MskCategoria 
            Height          =   330
            Left            =   990
            TabIndex        =   27
            Top             =   0
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "999.99.99.99"
            PromptChar      =   " "
         End
         Begin VB.Label LblUnidade 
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
            Height          =   255
            Left            =   3690
            TabIndex        =   32
            Top             =   990
            Width           =   1215
         End
         Begin VB.Label LblCusto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Custo:"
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
            Left            =   255
            TabIndex        =   31
            Top             =   585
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
            Left            =   0
            TabIndex        =   30
            Top             =   1020
            Width           =   1485
         End
         Begin VB.Label LblDtBase 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E0E0E0&
            Caption         =   "Data Base:"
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
            Left            =   4275
            TabIndex        =   29
            Top             =   600
            Width           =   960
         End
         Begin VB.Label lblCategoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   195
            Left            =   0
            TabIndex        =   28
            Top             =   75
            Width           =   885
         End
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
         Left            =   4680
         TabIndex        =   14
         Top             =   2325
         Width           =   975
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
         Left            =   5775
         TabIndex        =   15
         Top             =   2325
         Width           =   975
      End
      Begin MSDataListLib.DataCombo CboObras 
         Bindings        =   "TelaMatOrcados.frx":0E65
         Height          =   315
         Left            =   1770
         TabIndex        =   13
         Top             =   450
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "cere_tx_NumObra"
         BoundColumn     =   "cere_tx_NumObra"
         Text            =   "CboObras"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSAdodcLib.Adodc DatObras 
         Height          =   375
         Left            =   3600
         Top             =   195
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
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
         Caption         =   "DatObras"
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
      Begin MSAdodcLib.Adodc DatCategorias 
         Height          =   375
         Left            =   3570
         Top             =   630
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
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
         Caption         =   "DatCategorias"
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Número da Obra:"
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
         Left            =   195
         TabIndex        =   18
         Top             =   495
         Width           =   1515
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaMatOrcados.frx":0E7C
      Height          =   315
      Left            =   2805
      TabIndex        =   1
      Top             =   3360
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cere_cd_estruturado"
      BoundColumn     =   "cere_tx_numobra"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   615
      Top             =   510
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      Height          =   690
      Left            =   60
      TabIndex        =   16
      Top             =   3810
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
      _ExtentY        =   1217
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdRelOrca 
         Caption         =   "&Relatório de Acomp."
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
         Left            =   6450
         TabIndex        =   12
         Top             =   360
         Width           =   2310
      End
      Begin VB.CommandButton CmdExpCustos 
         Caption         =   "Exporta &Custos"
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
         TabIndex        =   11
         Top             =   360
         Width           =   2310
      End
      Begin VB.CommandButton CmdExpInsumos 
         Caption         =   "Exporta I&nsumos"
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
         Left            =   1290
         TabIndex        =   10
         Top             =   360
         Width           =   2325
      End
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
         Left            =   15
         TabIndex        =   9
         Top             =   360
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
         Left            =   7740
         TabIndex        =   8
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdImprimir 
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
         Left            =   6450
         TabIndex        =   7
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
         Left            =   5163
         TabIndex        =   6
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Botao_Fil 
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
         Left            =   3876
         TabIndex        =   5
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
         Left            =   2589
         TabIndex        =   4
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdInserir 
         BackColor       =   &H00000000&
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
         BackColor       =   &H00000000&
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
         Left            =   1302
         TabIndex        =   3
         Top             =   15
         Width           =   1020
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaMatOrcados.frx":0E91
      Height          =   3210
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5662
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Número da Obra"
      Columns(0).DataField=   "cere_tx_NumObra"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código da Categoria"
      Columns(1).DataField=   "cate_cd_estruturado"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   16
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "A"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue=   "Analítico"
      Columns(2).ValueItems(0).DisplayValue.vt=   8
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "S"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue=   "Sintético"
      Columns(2).ValueItems(1).DisplayValue.vt=   8
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   2
      Columns(2).Caption=   "Material"
      Columns(2).DataField=   "cate_tx_Descricao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Custo"
      Columns(3).DataField=   "maor_vl_custo"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   80
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "S"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(4).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(4).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(4).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(4).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(4).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(4).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(4).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(4).ValueItems(0).DisplayValue.vt=   9
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "N"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(4).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(4).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(4).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(4).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(4).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(4).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(4).ValueItems(1).DisplayValue.vt=   9
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   2
      Columns(4).Caption=   "Data Base"
      Columns(4).DataField=   "maor_dt_base"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   80
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "S"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(5).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(5).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(5).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(5).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(5).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(5).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(5).ValueItems(0).DisplayValue.vt=   9
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "N"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(5).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(5).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(5).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(5).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(5).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(5).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(5).ValueItems(1).DisplayValue.vt=   9
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Quantidade Total"
      Columns(5).DataField=   "maor_vl_qtdetotal"
      Columns(5).NumberFormat=   "###,##0.###0"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Unidade"
      Columns(6).DataField=   "maor_tx_unidade"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "CodCategoria"
      Columns(7).DataField=   "cate_cd_categoria"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   8
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=8"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1614"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1535"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=2223"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2143"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=5398"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=5318"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=2196"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=2117"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=530"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(32)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=1984"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=1905"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4).AllowSizing=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=529"
      Splits(0)._ColumnProps(39)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(41)=   "Column(4)._MinWidth=92875760"
      Splits(0)._ColumnProps(42)=   "Column(5).Width=1984"
      Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=1905"
      Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(5).AllowSizing=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=530"
      Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(50)=   "Column(6).Width=1508"
      Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=1429"
      Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(55)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(56)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=20"
      Splits(0)._ColumnProps(63)=   "Column(7).Visible=0"
      Splits(0)._ColumnProps(64)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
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
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=1"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=54,.parent=13,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=52,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=53,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=70,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=17"
      _StyleDefs(64)  =   "Named:id=33:Normal"
      _StyleDefs(65)  =   ":id=33,.parent=0"
      _StyleDefs(66)  =   "Named:id=34:Heading"
      _StyleDefs(67)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=34,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=35:Footing"
      _StyleDefs(70)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=36:Selected"
      _StyleDefs(72)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=37:Caption"
      _StyleDefs(74)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(75)  =   "Named:id=38:HighlightRow"
      _StyleDefs(76)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=39:EvenRow"
      _StyleDefs(78)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=40:OddRow"
      _StyleDefs(80)  =   ":id=40,.parent=33"
      _StyleDefs(81)  =   "Named:id=41:RecordSelector"
      _StyleDefs(82)  =   ":id=41,.parent=34"
      _StyleDefs(83)  =   "Named:id=42:FilterBar"
      _StyleDefs(84)  =   ":id=42,.parent=33"
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   8340
      Top             =   3285
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Número da Obra:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   855
      TabIndex        =   19
      Top             =   3405
      Width           =   1890
   End
End
Attribute VB_Name = "TelaMatOrcados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ERRLOOP As ADODB.Error
Dim STRERROR As String

Dim Chave As Integer
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long  ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Sub TelaValoresGlobais(GuardaOUPegaValores As String)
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
Private Sub HabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdImportar.Enabled = True
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        'CmdImportar.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdImportar.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaMatOrcados
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If

    HabilitaBotoes
    
    TDBGrid1.SetFocus
End Sub
Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub CboCategoria_Change()
    Dim XLT_GRUPOCAT    As String
    Dim XLI_POSICCAT    As Integer
    Dim XLO_CATEGORIA   As Object
    If CboCategoria.Text <> "" Then
        DatCategorias.Recordset.Bookmark = CboCategoria.SelectedItem
        MskCategoria.PromptInclude = False
        MskCategoria.Text = DatCategorias.Recordset.Fields("cate_cd_Estruturado").Value
        MskCategoria.PromptInclude = True
'
'        If Not funChecaCategoria(DatCategorias.Recordset.Fields("cate_cd_Estruturado").Value, "", "", "E") Then
'            DesabilitaBotoes
'        Else
'            HabilitaBotoes
'        End If
    End If
End Sub

Private Sub CboIndexador_Change()
    If Not IsNull(CboIndexador.SelectedItem) Then
        DatIndexador.Recordset.Bookmark = CboIndexador.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdAlterar_Click()
    Dim XLO_NOTA As Object
    
    TelaMatOrcados.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "A"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Alteração de Material Orçado"
    PanTipo.Visible = True
    PanGeral.Visible = True
    
    'mskCodMaterial.Text = Adodc1.Recordset.Fields("mate_cd_reduzido") & "-" & Adodc1.Recordset.Fields("mate_nr_digito")
    CboCategoria.BoundText = Adodc1.Recordset.Fields("cate_cd_estruturado")
    CboObras.BoundText = Adodc1.Recordset.Fields("cere_tx_NumObra")
    TxtCusto.Text = FunFormtCasaDesc(Adodc1.Recordset.Fields("maor_vl_custo"), 2)
    DtpDtBase.Value = Adodc1.Recordset.Fields("maor_dt_base")
    TxtVlQuantidadeItem.Text = FunFormtCasaDesc(Adodc1.Recordset.Fields("maor_vl_qtdetotal"), 4)
    TxtUnidade.Text = Adodc1.Recordset.Fields("maor_tx_unidade")
    
    MskCategoria.Enabled = False
    CboCategoria.Enabled = False
    CboObras.Enabled = False
    
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    TxtCusto.SetFocus
    TelaMatOrcados.MousePointer = vbDefault
End Sub

Private Sub CmdCancelar_Click()
    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    HabilitaBotoes
    'CmdConfirmar.Caption = "Confirmar"
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    If PanTipo.Tag = "R" Then
        CmdConfirmar.Top = CmdConfirmar.Top + 1420
        CmdCancelar.Top = CmdCancelar.Top + 1420
        PanTipo.Height = PanTipo.Height + 1420
    End If
End Sub

Private Sub CmdConfExp_Click()
    Dim XLT_SQL As String           'Prepara Select
    Dim XLO_DADOSEXP As Object      'Recordset com os dados preparados para exportação
    Dim XGT_LOCALARQ As String      'Caminho para gravação do arquivo
    Dim XLT_NUMOBRA As String       'Número da Obra (no arquivo de Centro de Custos)
    Dim XLT_CODESTRUT As String     'Código estruturado ajustado sem máscara
    Dim XLT_CODESTRUTANT As String  'Código estruturado anterior para checar consistência da Unidade
    Dim XLT_UNORCADAANT As String   'Unidade Orçada anterior para checar consistência da Unidade
    Dim XLF_INTEIRO As Integer      'Parte inteira do número
    Dim XLF_DECIMAL As Integer      'Parte decimal do número
    Dim XLF_SALDOESTOQUE As Double  'Saldo em estoque
    Dim XLF_COMPROMISSADO As Double 'Valor compromissado
    Dim XLF_DISPONIVEL As Double    'Valor disponivel para utilização na obra
    Dim XLT_DISPONIVEL As String    'Valor disponivel para utilização na obra
    Dim XLT_TEXTO As String         'String do registro do arquivo texto
    Dim XLT_CONSULTA As String      'Nome da consulta usada (com indexador diário, mensal ou não)
    Dim XLT_FILTROMOEDA As String   'Filtro de Moeda
    Dim XLF_COTACAO As Double       'Valor da cotação no mês a converter
    Dim XLO_DATA As Object
    Dim XLL_CODMOEDA As Long
    Dim XLT_DATA As String
    
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação de CUSTOS"
    DlgSalvar.DefaultExt = "txt"
    DlgSalvar.InitDir = App.Path
    DlgSalvar.FileName = "SOIMPCTA.TXT"
    'DlgSalvar.InitDir = "\\SERVIDOR\Sistemas\Sistemas Administrativos Financeiro\QualiFin\Fontes\ExpItau"
    'DlgSalvar.InitDir = "\\SERVIDOR\Sistemas\Sistemas Administrativos Financeiro\QualiFin\Fontes\ExpItau"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
    End If
    
    TelaMatOrcados.MousePointer = vbHourglass
    PanImportacao.Top = (TDBGrid1.Height - PanImportacao.Height) / 3
    PanImportacao.Left = (TDBGrid1.Width - PanImportacao.Width) / 2
    PanImportacao.Caption = "Exportando CUSTOS"
    PanImportacao.Visible = True
    
    'SELECIONA A CONSULTA
    XLT_FILTROMOEDA = ""
    XLT_CONSULTA = "consESTRelBalancoGeralSM"
    XLL_CODMOEDA = 0
    XLF_COTACAO = 1
    If CboIndexador.Text <> "" Then
        XLT_CONSULTA = "consESTRelBalancoGeral"
        XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
        If DatIndexador.Recordset.Fields("moed_tx_Indexacao") = "M" Then
            XLT_CONSULTA = "ConsESTRelBalancoGeralMes"
        End If
        XLT_FILTROMOEDA = " AND moed_cd_codmoeda = " & CStr(XLL_CODMOEDA)
        XLT_DATA = "01/" & CStr(Month(CVDate(DtpDtBase.Value))) & "/" & CStr(Year(CVDate(DtpDtBase.Value)))
        XLT_SQL = "SELECT * FROM CotacoesMoedas " & _
                    "WHERE moed_cd_codmoeda = " & CStr(XLL_CODMOEDA) & _
                     " AND cota_dt_datacotacao = " & FunNuloData(XLT_DATA, NomeSgbd)
        SubQOpenRecordset XLO_DATA, XLT_SQL, Estatico
        If XLO_DATA.EOF And XLO_DATA.BOF Then
            XLF_COTACAO = 1  ' Se não houver cotação usa o valor em real
        Else
            XLF_COTACAO = XLO_DATA!cota_vl_valor
        End If
        XLO_DATA.Close
    End If
    
    XLT_SQL = "SELECT ConsESTexpInsumos.*, " & _
                  "ISNULL((" & _
                        "SELECT SUM(QtdFinal*ValorUnitario/cota_vl_valor) " & _
                        "FROM " & XLT_CONSULTA & " " & _
                        "WHERE " & XLT_CONSULTA & ".empr_cd_Empresa = " & CStr(PCodEmpresa) & " AND " & _
                              XLT_CONSULTA & ".CodPcrDestino = ConsESTexpInsumos.cere_cd_pcr AND " & _
                              "Tipo = 'E'  AND " & _
                              XLT_CONSULTA & ".cate_cd_estruturado = ConsESTexpInsumos.cate_cd_estruturado " & _
                              XLT_FILTROMOEDA & _
                  "),0) AS ENTRADA " & _
              "FROM ConsESTexpInsumos " & _
              "WHERE empr_cd_empresa = " & CStr(PCodEmpresa)
    SubQOpenRecordset XLO_DADOSEXP, XLT_SQL, Estatico
    
    Open XGT_LOCALARQ For Output As #1
    
    Do While Not XLO_DADOSEXP.EOF
        If XLT_CODESTRUTANT = XLO_DADOSEXP!cate_cd_estruturado Then
            MsgBox "Existem produtos com Unidades diferentes da orçada para a categoria " & XLO_DADOSEXP!cate_cd_estruturado & " Verifique no cadastro de materiais e retorne para gerar o arquivo de exportação.", vbCritical + vbOKOnly, "VERIFIQUE"
            Close #1
            Call Kill(XGT_LOCALARQ)
            PanImportacao.Visible = False
            TelaMatOrcados.MousePointer = vbDefault
            MsgBox "Exportação NÃO Realizada.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        XLT_NUMOBRA = Left((XLO_DADOSEXP!cere_tx_NumObra + "       "), 7)
        XLT_CODESTRUTANT = XLO_DADOSEXP!cate_cd_estruturado
        XLT_UNORCADAANT = FunNulo(XLO_DADOSEXP!cate_tx_UnOrcado)
        XLT_CODESTRUT = Left(XLT_CODESTRUTANT, 1) & _
                        Mid(XLT_CODESTRUTANT, 3, 2) & _
                        Mid(XLT_CODESTRUTANT, 6, 3)
        
        XLF_SALDOESTOQUE = XLO_DADOSEXP!ValorTotal
        XLF_COMPROMISSADO = XLO_DADOSEXP!Entrada * XLF_COTACAO
        
        XLF_DISPONIVEL = XLF_COMPROMISSADO - XLF_SALDOESTOQUE
        XLF_INTEIRO = Int(XLF_DISPONIVEL)
        XLF_DECIMAL = Int((XLF_DISPONIVEL - XLF_INTEIRO) * 100)
        XLT_DISPONIVEL = Trim(Str(XLF_INTEIRO) + "." + Format(XLF_DECIMAL, "00"))
        XLT_DISPONIVEL = Right(("000000000000" & XLT_DISPONIVEL), 12)
        
        XLT_TEXTO = XLT_NUMOBRA & _
                    XLT_CODESTRUT & _
                    XLT_DISPONIVEL      '& Chr(13)
                    
        Print #1, XLT_TEXTO
        
        XLO_DADOSEXP.MoveNext
    Loop
    Close #1
    
    TelaMatOrcados.MousePointer = vbDefault
    PanImportacao.Visible = False
    MsgBox "Exportação Realizada com Sucesso.", vbExclamation, "ATENÇÃO"
    
    Call CmdRetExp_Click
    Exit Sub
End Sub

Private Sub CmdConfirmar_Click()
    Dim XLL_ULTPCR          As Long
    Dim XLI_ULTNIVEL        As Integer
    Dim XLI_TAMNIVEL        As Integer
    Dim XLT_TIPO            As String
    Dim XLT_NIVELSUPER      As String
    Dim XLT_ALMOXCENTRAL    As String
    Dim XLT_CONTRESTOQUE    As String
    Dim XLO_EXISTE          As Object
    Dim XLO_ALMOXARIFADO    As Object
    Dim XLO_MATERIAIS       As Object
    Dim XLT_CODESTRUTSM     As String   'Código estruturado do PCR sem máscara
    Dim XLL_CATEGORIA       As Long
    
    'On Error GoTo MostraErro
    'Imprime relatório
    If PanTipo.Tag = "R" Then
        ImprimeRel
        PanTipo.Visible = False
        PanTipo.Enabled = False
        PanBotoes.Enabled = True
        HabilitaBotoes
        CmdConfirmar.Top = CmdConfirmar.Top + 1420
        CmdCancelar.Top = CmdCancelar.Top + 1420
        PanTipo.Height = PanTipo.Height + 1420
        
        TDBGrid1.Enabled = True
        TDBGrid1.SetFocus
        Exit Sub
    End If
    
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioCBO(CboObras, "O Número da Obra é Obrigatório") Then Exit Sub
    If FunObrigatorioCBO(CboCategoria, "O Material é Obrigatório") Then Exit Sub
    
    XLL_CATEGORIA = FunNulo(DatCategorias.Recordset!cate_cd_categoria.Value)
    If PanTipo.Tag = "I" Then
        XGT_SQL = "SELECT * FROM MateriaisOrcados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & CboObras.Text & "' AND " & _
                         "cate_cd_categoria = " & Str(XLL_CATEGORIA)
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            MsgBox "Este Material já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboCategoria.SetFocus
            XLO_EXISTE.Close
            Exit Sub
        End If
        XLO_EXISTE.Close
    End If
        
    Conexao.BeginTrans
    If PanTipo.Tag = "I" Then
        XGT_SQL = "INSERT INTO MateriaisOrcados (" & _
                      "empr_cd_empresa, " & _
                      "cate_cd_Categoria, " & _
                      "cere_tx_NumObra, " & _
                      "maor_vl_custo, " & _
                      "maor_dt_base, " & _
                      "maor_vl_qtdetotal, " & _
                      "maor_tx_unidade) "
        XGT_SQL = XGT_SQL & _
                  "VALUES (" & _
                      CStr(PCodEmpresa) & ", " & _
                      CStr(XLL_CATEGORIA) & ", '" & _
                      CboObras.Text & "', " & _
                      Str(CSng(TxtCusto.Text)) & ", " & _
                      FunNuloData(DtpDtBase.Value, NomeSgbd) & ", " & _
                      Str(CSng(TxtVlQuantidadeItem.Text)) & ", '" & _
                      TxtUnidade.Text & "')"
        Conexao.Execute XGT_SQL
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    Else    'Alteração
        XGT_SQL = "UPDATE MateriaisOrcados SET" & _
                        " maor_vl_custo = " & Str(CSng(TxtCusto.Text)) & _
                        ", maor_dt_base = " & FunNuloData(DtpDtBase.Value, NomeSgbd) & _
                        ", maor_vl_qtdetotal = " & Str(CSng(TxtVlQuantidadeItem.Text)) & _
                        ", maor_tx_unidade = '" & FunNulo(TxtUnidade.Text) & "' " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & CboObras.Text & "' AND " & _
                         "cate_cd_categoria = " & CStr(XLL_CATEGORIA)
        Conexao.Execute XGT_SQL
    End If
    Conexao.CommitTrans
    If PanTipo.Tag = "I" Then
        FRM_QUANTID = funOperacaoQuantid("+")
    End If
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    'If PanTipo.Tag <> "I" Then
    '    cboLocalizar.BoundText = PanTipo.Tag
    '    Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    'End If
    
    PanTipo.Visible = False
    PanTipo.Enabled = False
    PanBotoes.Enabled = True
    HabilitaBotoes
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    Exit Sub
    
MostraErro:

   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each ERRLOOP In Conexao.Errors
      STRERROR = "Error #" & ERRLOOP.Number & vbCr & _
         "   " & ERRLOOP.Description & vbCr & _
         "   (Source: " & ERRLOOP.Source & ")" & vbCr & _
         "   (SQL State: " & ERRLOOP.SQLState & ")" & vbCr & _
         "   (NativeError: " & ERRLOOP.NativeError & ")" & vbCr

   MsgBox STRERROR, vbCritical + vbOKOnly, "ATENÇÃO !!!"
   Next

   Resume Next

    
End Sub

Private Sub CmdExpCustos_Click()
    PanBotoes.Enabled = False
    PanCustos.Enabled = True
    PanCustos.Tag = "R"
    PanCustos.Top = (TDBGrid1.Height - PanCustos.Height) / 2
    PanCustos.Left = (TDBGrid1.Width - PanCustos.Width) / 2
    PanCustos.Visible = True
    DtpDtBase.Value = Date
End Sub

Private Sub CmdExpInsumos_Click()
    Dim XLT_SQL As String           'Prepara Select
    Dim XLO_DADOSEXP As Object      'Recordset com os dados preparados para exportação
    Dim XGT_ARQUIVO  As String      'Nome do arquivo para exportação
    Dim XGT_LOCALARQ As String      'Caminho para gravação do arquivo
    Dim XLT_NUMOBRA As String       'Número da Obra (no arquivo de Centro de Custos)
    Dim XLT_CODESTRUT As String     'Código estruturado ajustado sem máscara
    Dim XLT_CODESTRUTANT As String  'Código estruturado anterior para checar consistência da Unidade
    Dim XLT_UNORCADAANT As String   'Unidade Orçada anterior para checar consistência da Unidade
    Dim XLT_QTDMATERIAL As String   'Quantidade de material
    Dim XLF_QTDMAT As Double        'Quantidade de material
    Dim XLF_INTEIRO As Integer      'Parte inteira do número
    Dim XLF_DECIMAL As Integer      'Parte decimal do número
    Dim XLT_VALORMEDIO As String    'Valor médio do material
    Dim XLF_VALMEDIO As Double      'Valor médio do material
    Dim XLT_TEXTO As String         'String do registro do arquivo texto
    
    
    DlgSalvar.DialogTitle = "Arquivo de Exportação de INSUMOS"
    DlgSalvar.DefaultExt = "txt"
    DlgSalvar.InitDir = App.Path
    DlgSalvar.FileName = "SOIMPEST.TXT"
    'DlgSalvar.InitDir = "\\SERVIDOR\Sistemas\Sistemas Administrativos Financeiro\QualiFin\Fontes\ExpItau"
    'DlgSalvar.InitDir = "\\SERVIDOR\Sistemas\Sistemas Administrativos Financeiro\QualiFin\Fontes\ExpItau"
    DlgSalvar.CancelError = False
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
        XGT_ARQUIVO = DlgSalvar.FileTitle
    End If
    
    TelaMatOrcados.MousePointer = vbHourglass
    PanImportacao.Top = (TDBGrid1.Height - PanImportacao.Height) / 3
    PanImportacao.Left = (TDBGrid1.Width - PanImportacao.Width) / 2
    PanImportacao.Caption = "Exportando INSUMOS"
    PanImportacao.Visible = True
    
    Open XGT_LOCALARQ For Output As #1
    
    XLT_SQL = "SELECT * FROM ConsESTexpInsumos " & _
              "WHERE empr_cd_empresa = " & CStr(PCodEmpresa)
    SubQOpenRecordset XLO_DADOSEXP, XLT_SQL, Estatico
    Do While Not XLO_DADOSEXP.EOF
        If XLT_CODESTRUTANT = XLO_DADOSEXP!cate_cd_estruturado Then
            MsgBox "Existem produtos com Unidades diferentes da orçada para a categoria " & XLO_DADOSEXP!cate_cd_estruturado & " Verifique no cadastro de materiais e retorne para gerar o arquivo de exportação.", vbCritical + vbOKOnly, "VERIFIQUE"
            Close #1
            Call Kill(XGT_LOCALARQ)
            PanImportacao.Visible = False
            TelaMatOrcados.MousePointer = vbDefault
            MsgBox "Exportação NÃO Realizada.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        XLT_NUMOBRA = Left((XLO_DADOSEXP!cere_tx_NumObra + "       "), 7)
        XLT_CODESTRUTANT = XLO_DADOSEXP!cate_cd_estruturado
        XLT_UNORCADAANT = FunNulo(XLO_DADOSEXP!cate_tx_UnOrcado)
        XLT_CODESTRUT = Left(XLT_CODESTRUTANT, 1) & _
                        Mid(XLT_CODESTRUTANT, 3, 2) & _
                        Mid(XLT_CODESTRUTANT, 6, 3)
        XLF_QTDMAT = XLO_DADOSEXP!QtdMaterial
        XLF_INTEIRO = Int(XLF_QTDMAT)
        XLF_DECIMAL = Int((XLF_QTDMAT - XLF_INTEIRO) * 100)
        XLT_QTDMATERIAL = Trim(Str(XLF_INTEIRO) + "." + Format(XLF_DECIMAL, "00"))
        XLT_QTDMATERIAL = Right(("000000000000" & XLT_QTDMATERIAL), 12)
        If XLO_DADOSEXP!QtdMaterial > 0 Then
            XLF_VALMEDIO = XLO_DADOSEXP!ValorTotal / XLO_DADOSEXP!QtdMaterial
        Else
            XLF_VALMEDIO = XLO_DADOSEXP!ValorHistorico / XLO_DADOSEXP!NumMateriais
        End If
        XLF_INTEIRO = Int(XLF_VALMEDIO)
        XLF_DECIMAL = Int((XLF_VALMEDIO - XLF_INTEIRO) * 100)
        XLT_VALORMEDIO = Trim(Str(XLF_INTEIRO) + "." + Format(XLF_DECIMAL, "00"))
        XLT_VALORMEDIO = Right(("000000000000" & XLT_VALORMEDIO), 12)
        
        XLT_TEXTO = XLT_NUMOBRA & _
                    XLT_CODESTRUT & _
                    XLT_QTDMATERIAL & _
                    XLT_VALORMEDIO     '& Chr(13)
                    
        Print #1, XLT_TEXTO
        
        XLO_DADOSEXP.MoveNext
    Loop
    Close #1
    
    TelaMatOrcados.MousePointer = vbDefault
    PanImportacao.Visible = False
    MsgBox "Exportação Realizada com Sucesso.", vbExclamation, "ATENÇÃO"
    
    Exit Sub

End Sub

Private Sub CmdImportar_Click()
    Dim XLO_PARCELA As Object   'Recordset para abrir as parcelas
    Dim XLT_NUMOBRA As String   'Armazena o Número da Obra
    Dim XLT_CATEGORIA As String  'Armazena o código do material
    Dim XLF_CUSTO As Double     'Armazena o custo do material
    Dim XLD_DATABASE As Date    'Data Base do custo apresentado
    Dim XLF_QTDE As Double      'Quantidade Total
    Dim XLT_UNIDADE As String   'Unidade
    Dim XLT_TEXTO As String     'Text do string
    Dim XLT_SQL As String       'Prepara Select
    Dim XLO_EXISTE As Object    'Objeto para verificação dos dados
    Dim XLT_EXISTEMAT As String 'Identifica se existe o material importado
    Dim XLL_CODCATEGORIA As Long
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

    Conexao.BeginTrans
    Open XGT_LOCALARQ For Input Access Read As #1
    While Not EOF(1)
       Input #1, XLT_TEXTO

       XLT_NUMOBRA = Trim(Mid(XLT_TEXTO, 1, 7))
       XLT_CATEGORIA = Trim(Mid(XLT_TEXTO, 8, 6))
       'Categoria da Costa Andrade
       XLT_CATEGORIA = Mid(XLT_CATEGORIA, 1, 1) + "." + Mid(XLT_CATEGORIA, 2, 2) + "." + Mid(XLT_CATEGORIA, 4, 3)
       'Exemplo da APAE
       'XLT_CATEGORIA = "0" + Mid(XLT_CATEGORIA, 1, 1) + ".0" + Mid(XLT_CATEGORIA, 2, 2)
       XLF_CUSTO = Val(Mid(XLT_TEXTO, 14, 15))
       XLD_DATABASE = "01/" & Mid(XLT_TEXTO, 29, 2) & "/" & Mid(XLT_TEXTO, 31, 4)
       XLF_QTDE = Val(Mid(XLT_TEXTO, 35, 15))
       XLT_UNIDADE = Trim(Mid(XLT_TEXTO, 50, 5))
      
       'Checar existência da Obra no QualiMAT - se não existir emitir mensagem e sair da rotina
        XGT_SQL = "SELECT * FROM CentroResultados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & XLT_NUMOBRA & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If XLO_EXISTE.EOF Then
            MsgBox "Esta Obra não foi associada a um Centro de Custo. Associe e retorne à importação.", vbCritical + vbOKOnly, "ATENÇÃO"
            XLO_EXISTE.Close
            Conexao.RollbackTrans
            Close #1
            PanImportacao.Visible = False
            Exit Sub
        End If
        XLO_EXISTE.Close
       
        XLL_NUMREG = XLL_NUMREG + 1
       'Checar existência do Insumo na tabela de materiais - se não existir enviar mensagem,
       'não gravar e continuar com outro insumo
        XLT_EXISTEMAT = "S"
        XGT_SQL = "SELECT * FROM Categorias " & _
                   "WHERE cate_cd_estruturado = '" & XLT_CATEGORIA & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            XLT_EXISTEMAT = "N"
            XLL_CODCATEGORIA = XLO_EXISTE!cate_cd_categoria
            MsgBox "O Material " & XLT_CATEGORIA & " não possui associação na tabela de categorias. A importação será realizada sem este material.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
        XLO_EXISTE.Close
      
       'Gravar dados importados
       'Verificar se existe Empresa, NumObra e Material - se existir atualizar, senão criar
        If XLT_EXISTEMAT = "S" Then
            XGT_SQL = "SELECT * FROM MateriaisOrcados " & _
                       "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                             "cere_tx_NumObra = '" & XLT_NUMOBRA & "' AND " & _
                             "cate_cd_categoria = " & CStr(XLL_CODCATEGORIA)
            SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
            If XLO_EXISTE.EOF Then
                XLO_EXISTE.AddNew
                XLO_EXISTE!empr_cd_empresa = PCodEmpresa
                XLO_EXISTE!cate_cd_categoria = XLL_CODCATEGORIA
                XLO_EXISTE!cere_tx_NumObra = XLT_NUMOBRA
                XLL_NUMREGI = XLL_NUMREGI + 1
            Else
                XLL_NUMREGA = XLL_NUMREGA + 1
            End If
            XLO_EXISTE!maor_vl_custo = XLF_CUSTO
            XLO_EXISTE!maor_dt_base = XLD_DATABASE
            XLO_EXISTE!maor_vl_qtdetotal = XLF_QTDE
            XLO_EXISTE!maor_tx_unidade = XLT_UNIDADE
            
            XLO_EXISTE.Update
            XLO_EXISTE.Close
        End If
        PanImportacao.Caption = "IMPORTANDO MATERIAL " & XLT_CATEGORIA & " -  TOTAL: " & CStr(XLL_NUMREG) & "  -  INSERIDOS: " & CStr(XLL_NUMREGI) & "   -   ALTERADOS: " & CStr(XLL_NUMREGA)
            
    Wend
    Conexao.CommitTrans
    MsgBox ("Importacao realizada c/ sucesso !")
    PanImportacao.Visible = False
Close #1
    
End Sub

Private Sub CmdImprimir_Click()
    DesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Materiais Orçados")
    HabilitaBotoes
End Sub
Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdLimparIndexador_Click()
    CboIndexador.Text = ""
    CboIndexador.BoundText = ""
End Sub

Private Sub CmdRelOrca_Click()
    'TelaMatOrcados.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "R"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Relatório de Acompanhamento Orçamentário"
    PanGeral.Visible = False
    CmdConfirmar.Top = CmdConfirmar.Top - 1420
    CmdCancelar.Top = CmdCancelar.Top - 1420
    PanTipo.Height = PanTipo.Height - 1420
    PanTipo.Visible = True
End Sub
    
    
    
Private Sub ImprimeRel()
    Dim XLT_SQL  As String
    Dim XLT_NUMOBRA As String
    
    'variaveis
    Dim XLT_TEXTOALMOXAR    As String

    Screen.MousePointer = vbHourglass

    'almoxarifado
    If CboObras.BoundText <> "" Then
        XLT_TEXTOALMOXAR = "Obra: " & CboObras.Text
        XLT_NUMOBRA = CboObras.Text
    Else
        MsgBox "É necessário informar o almoxarifado", _
        vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    'CRIA query relatorio
    XLT_SQL = "SELECT " & _
                "dbo.ConsESTMateriaisOrcados.*, " & _
                "dbo.ConsESTexpInsumos.QtdMaterial, " & _
                "dbo.ConsESTexpInsumos.ValorTotal, " & _
                "dbo.ConsESTexpInsumos.ValorHistorico, " & _
                "dbo.ConsESTexpInsumos.cere_cd_Pcr, " & _
                "dbo.ConsESTexpInsumos.cate_tx_UnOrcado, " & _
                "dbo.ConsESTexpInsumos.unFornecimento, " & _
                "dbo.ConsESTexpInsumos.NumMateriais, " & _
                "ISNULL((" & _
                    "SELECT SUM(QtdFinal*ValorUnitario) " & _
                    "FROM consESTRelBalancoGeralSM " & _
                    "WHERE consESTRelBalancoGeralSM.empr_cd_Empresa = " & CStr(PCodEmpresa) & "  AND " & _
                          "consESTRelBalancoGeralSM.CodPcrDestino= ConsESTexpInsumos.cere_cd_pcr AND " & _
                          "Tipo = 'E'  AND " & _
                          "consESTRelBalancoGeralSM.cate_cd_estruturado = ConsESTexpInsumos.cate_cd_estruturado " & _
                "),0) AS ENTRADA " & _
            "FROM dbo.ConsESTMateriaisOrcados LEFT OUTER JOIN " & _
                    "dbo.ConsESTexpInsumos ON dbo.ConsESTMateriaisOrcados.cere_tx_NumObra = dbo.ConsESTexpInsumos.cere_tx_NumObra AND " & _
                                             "dbo.ConsESTMateriaisOrcados.cate_cd_estruturado = dbo.ConsESTexpInsumos.cate_cd_estruturado " & _
            "WHERE ConsESTMateriaisOrcados.empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                  "ConsESTMateriaisOrcados.cere_tx_NumObra = '" & XLT_NUMOBRA & "' " & _
            "ORDER BY  ConsESTMateriaisOrcados.cere_tx_NumObra, ConsESTMateriaisOrcados.cate_cd_estruturado"

    'abre query
    SubQOpenRecordset XGO_QUERYREL, XLT_SQL, Estatico

    If XGO_QUERYREL.RecordCount = 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "Não Existem Registros para a obra selecionada.", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If

    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_RSCABECALHO, XGT_SQL, Estatico

    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Relatório de Acompanhamento Orçamentário"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelOrcamento.rpt", 1)
    
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1

    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)

    'Almoxarifado
    XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)

    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    '***************************************

    'apresenta relatorio
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""

    Screen.MousePointer = vbDefault
End Sub

Private Sub CmdRetExp_Click()
    PanBotoes.Enabled = True
    PanCustos.Visible = False
    HabilitaBotoes
    'CmdConfirmar.Caption = "Confirmar"
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    DesabilitaBotoes
    
    Set Formulario = TelaMatOrcados
    TelaValoresGlobais "P"
    TelaOrdem.Show 1
    TelaValoresGlobais "G"
    HabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
    
End Sub
Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub
Private Sub CmdExcluir_Click()
    
    If CmdExcluir.Caption = "&Excluir" Then
        'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
    End If
    Dim Houve_Erro As Integer
    Dim XLT_SQL As String

    Houve_Erro = False
    
    DesabilitaBotoes
    
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical + vbDefaultButton2, "CUIDADO") = vbYes Then 'Confirma exclusão
       On Error GoTo RotuloErro
       
       Conexao.BeginTrans
       XLT_SQL = "DELETE FROM MateriaisOrcados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & Adodc1.Recordset.Fields("cere_tx_NumObra").Value & "' AND " & _
                         "mate_cd_Reduzido = " & CStr(Adodc1.Recordset.Fields("mate_cd_reduzido").Value)
       Conexao.Execute XLT_SQL
       Conexao.CommitTrans

       If Houve_Erro = False Then
          FRM_QUANTID = funOperacaoQuantid("-")
          subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       End If
    End If
    
    HabilitaBotoes
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   MsgBox "O Material Orçado não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
   Houve_Erro = True
   Resume Next
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub
Private Sub CmdInserir_Click()
    Dim XLO_ALMOXARIFADO As Object
    TelaMatOrcados.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "I"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Inserção de Material Orçado"
    PanTipo.Visible = True
    PanGeral.Visible = True
    
    MskCategoria.PromptInclude = False
    MskCategoria.Text = ""
    MskCategoria.PromptInclude = True
    CboCategoria.BoundText = ""
    CboObras.BoundText = ""
    TxtCusto.Text = "0"
    DtpDtBase.Value = Now
    TxtVlQuantidadeItem.Text = 0
    TxtUnidade.Text = ""
    
    MskCategoria.Enabled = True
    CboCategoria.Enabled = True
    CboObras.Enabled = True
    
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    CboObras.SetFocus
    TelaMatOrcados.MousePointer = vbDefault
End Sub
Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
End Sub

Private Sub MskCategoria_GotFocus()
    subSelecionaMSK MskCategoria
End Sub


Private Sub MskCategoria_LostFocus()
    MskCategoria.PromptInclude = False
    If MskCategoria.Text <> "" Then
        MskCategoria.PromptInclude = True
        CboCategoria.BoundText = MskCategoria.Text
        If CboCategoria.Text = "" Then
            MsgBox "Não existe item de Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCategoria.SetFocus
        End If
    Else
        CboCategoria.Text = ""
    End If
    MskCategoria.PromptInclude = True
End Sub


Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaMatOrcados
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
End Sub
Private Sub Form_Activate()
    subrecarregadadosNV Adodc1, "", "cere_tx_NumObra", "", "SELECT * FROM ConsESTMateriaisOrcados WHERE empr_cd_empresa=" & PCodEmpresa
    Set Formulario = TelaMatOrcados
    If Not PRIMEIRAVEZ Then
        TelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
Private Sub Form_Load()
    Set Formulario = TelaMatOrcados
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaMatOrcados"
    
    MskCategoria.Mask = pCategoriaMascara
    xLocalDescricao = "Número da Obra"
    subCarregaDadosNV Adodc1, "", "cere_tx_NumObra", "", "SELECT * FROM ConsESTMateriaisOrcados WHERE empr_cd_empresa=" & PCodEmpresa
        
'carrega as categorias
    subConectarControleDadosNV DatCategorias, "SELECT * FROM ConsGENCatCombo WHERE cate_cd_UltNivel = " & CStr(pCategoriaNivel) & " ORDER BY cate_cd_Estruturado", Estatico

    
    'Carrega Indexadores
    XGT_SQL = "SELECT * FROM Moedas"
    subConectarControleDadosNV DatIndexador, XGT_SQL, Estatico

'MATERIAIS
'    XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
'    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    
'OBRAS
    XGT_SQL = "SELECT DISTINCT cere_tx_NumObra " & _
              "FROM CentroResultados " & _
              "WHERE cere_tx_NumObra is not null AND " & _
                    "empr_cd_empresa = " & CStr(PCodEmpresa) & _
                    "AND cere_tx_NumObra <> '' " & _
             " ORDER BY cere_tx_NumObra"
    subConectarControleDadosNV DatObras, XGT_SQL, Estatico
    
    
    HabilitaBotoes
    
    filtra_especial = True
    
    TelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

End Sub
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaMatOrcados"
End Sub

Private Sub TxtCusto_GotFocus()
    subSelecionaTXT TxtCusto
End Sub


Private Sub TxtCusto_LostFocus()
    If Not IsNumeric(TxtCusto.Text) Then
        MsgBox "O Custo deste material tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtCusto.Text = FunFormtCasaDesc("0", 0)
    Else
        TxtCusto.Text = FunFormtCasaDesc(TxtCusto.Text, 0)
    End If
End Sub


Private Sub TxtVlQuantidadeItem_GotFocus()
    subSelecionaTXT TxtVlQuantidadeItem
End Sub


Private Sub TxtVlQuantidadeItem_LostFocus()
    If IsNumeric(TxtVlQuantidadeItem.Text) Then
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TxtVlQuantidadeItem.Text, 4)
    Else
        MsgBox "O Valor da Quantidade tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc("0", 4)
    End If
End Sub


