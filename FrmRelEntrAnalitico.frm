VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelEntrAnalitico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Relatório de Entrada de Materiais - Analítico por Período"
   ClientHeight    =   5115
   ClientLeft      =   525
   ClientTop       =   2040
   ClientWidth     =   8865
   Icon            =   "FrmRelEntrAnalitico.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5115
   ScaleWidth      =   8865
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatIndexador 
      Height          =   330
      Left            =   3180
      Top             =   4680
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
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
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
      Left            =   7320
      TabIndex        =   33
      Top             =   4680
      Width           =   1335
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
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
      Left            =   5640
      TabIndex        =   32
      Top             =   4680
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   4575
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      Begin VB.Frame FraNomeMaterial 
         Caption         =   "Apresenta a Descrição do Material Por: "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   3960
         TabIndex        =   41
         Top             =   3900
         Width           =   4455
         Begin VB.OptionButton OptBasico 
            Caption         =   "Identificação"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   43
            Top             =   200
            Value           =   -1  'True
            Width           =   1455
         End
         Begin VB.OptionButton OptGenerico 
            Caption         =   "Nome Generico"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1740
            TabIndex        =   42
            Top             =   200
            Width           =   1935
         End
      End
      Begin VB.Frame FraApresentaTotal 
         Caption         =   " Apresenta Sub Total "
         ForeColor       =   &H00000000&
         Height          =   630
         Left            =   6600
         TabIndex        =   38
         Top             =   3180
         Width           =   1815
         Begin VB.OptionButton OptSubTotalNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   960
            TabIndex        =   40
            Top             =   180
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptSubTotalSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   39
            Top             =   200
            Width           =   735
         End
      End
      Begin VB.Frame FraValores 
         Caption         =   "Indexador"
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   3960
         TabIndex        =   37
         Top             =   3180
         Width           =   2535
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "FrmRelEntrAnalitico.frx":2AFA
            Height          =   315
            Left            =   120
            TabIndex        =   46
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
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
            Left            =   2040
            TabIndex        =   47
            Top             =   240
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":2B15
            Picture         =   "FrmRelEntrAnalitico.frx":2F67
         End
      End
      Begin Threed.SSPanel PanOrigem 
         Height          =   840
         Left            =   120
         TabIndex        =   12
         Top             =   1560
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   1482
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
         Begin Threed.SSCommand CmdLimpaFornecedor 
            Height          =   315
            Left            =   7800
            TabIndex        =   16
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":3079
            Picture         =   "FrmRelEntrAnalitico.frx":34CB
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmRelEntrAnalitico.frx":35DD
            Height          =   315
            Left            =   1200
            TabIndex        =   14
            Top             =   60
            Width           =   6495
            _ExtentX        =   11456
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_Fantasia"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimpaCrOrigem 
            Height          =   315
            Left            =   7800
            TabIndex        =   19
            Top             =   450
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":35F9
            Picture         =   "FrmRelEntrAnalitico.frx":3A4B
         End
         Begin MSDataListLib.DataCombo CboCrOrigem 
            Bindings        =   "FrmRelEntrAnalitico.frx":3B5D
            Height          =   315
            Left            =   2400
            TabIndex        =   18
            Top             =   480
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "cere_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskCrOrigem 
            Height          =   315
            Left            =   1200
            TabIndex        =   17
            Top             =   450
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label LblCrOrigem 
            Alignment       =   1  'Right Justify
            Caption         =   "C. C. Origem:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   510
            Width           =   945
         End
         Begin VB.Label LblFornecedor 
            Alignment       =   1  'Right Justify
            Caption         =   "Fornecedor:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   13
            Top             =   140
            Width           =   945
         End
      End
      Begin VB.Frame FraNatureza 
         Caption         =   " Natureza da Operação "
         ForeColor       =   &H00000000&
         Height          =   2040
         Left            =   120
         TabIndex        =   20
         Top             =   2460
         Width           =   3675
         Begin VB.CheckBox ChkFatura 
            Caption         =   "Consignação - Fatura"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   45
            Top             =   941
            Width           =   2055
         End
         Begin VB.CommandButton CmdTodasNaturezas 
            Caption         =   "&Todas"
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
            Left            =   2640
            TabIndex        =   44
            Top             =   1560
            Width           =   855
         End
         Begin VB.CheckBox ChkInventario 
            Caption         =   "Ajuste de Inventário"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   26
            Top             =   1680
            Width           =   2055
         End
         Begin VB.CheckBox ChkTransferencia 
            Caption         =   "Transferência de Estoque"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   1435
            Width           =   2235
         End
         Begin VB.CheckBox ChkDevolucao 
            Caption         =   "Devolução Consumo"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   24
            Top             =   1188
            Width           =   2055
         End
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignação - Remessa"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   23
            Top             =   694
            Width           =   2055
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doação"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   22
            Top             =   447
            Width           =   2055
         End
         Begin VB.CheckBox ChkNormal 
            Caption         =   "Compra"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   21
            Top             =   200
            Value           =   1  'Checked
            Width           =   2055
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   3960
         TabIndex        =   27
         Top             =   2520
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   29
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   60358657
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   31
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   60358657
            CurrentDate     =   37426
         End
         Begin VB.Label LblInicio 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   260
            Width           =   465
         End
         Begin VB.Label LblFim 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Fim:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2400
            TabIndex        =   30
            Top             =   260
            Width           =   315
         End
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   840
         Left            =   120
         TabIndex        =   6
         Top             =   685
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   1482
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
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmRelEntrAnalitico.frx":3B77
            Height          =   330
            Left            =   3600
            TabIndex        =   9
            Top             =   80
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DESCCOMBO"
            BoundColumn     =   "cate_cd_Estruturado"
            Text            =   "CboCategoria"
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
            Height          =   315
            Left            =   1200
            TabIndex        =   8
            Top             =   80
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   20
            Mask            =   "XXXXXXXXXXXXXXXXXXXX"
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimpCategoria 
            Height          =   315
            Left            =   7800
            TabIndex        =   10
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":3B92
            Picture         =   "FrmRelEntrAnalitico.frx":3FE4
         End
         Begin MSDataListLib.DataCombo CboMaterial 
            Bindings        =   "FrmRelEntrAnalitico.frx":40F6
            Height          =   330
            Left            =   2160
            TabIndex        =   34
            Top             =   450
            Width           =   5535
            _ExtentX        =   9763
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
         Begin Threed.SSCommand CmdLimpaMaterial 
            Height          =   315
            Left            =   7800
            TabIndex        =   35
            Top             =   450
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":4111
            Picture         =   "FrmRelEntrAnalitico.frx":4563
         End
         Begin MSMask.MaskEdBox MskMaterial 
            Height          =   315
            Left            =   1200
            TabIndex        =   36
            Top             =   450
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   7
            Mask            =   "#####-#"
            PromptChar      =   " "
         End
         Begin VB.Label LblCategoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Categoria:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   405
            TabIndex        =   7
            Top             =   140
            Width           =   720
         End
         Begin VB.Label LblCodMaterial 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Material:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   11
            Top             =   510
            Width           =   600
         End
      End
      Begin Threed.SSPanel PanAlmoxarifado 
         Height          =   470
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   829
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.34
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSCommand CmdLimpaAlmoxarifado 
            Height          =   315
            Left            =   7800
            TabIndex        =   5
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrAnalitico.frx":4675
            Picture         =   "FrmRelEntrAnalitico.frx":4AC7
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelEntrAnalitico.frx":4BD9
            Height          =   315
            Left            =   2400
            TabIndex        =   4
            Top             =   80
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "cere_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskAlmoxarifado 
            Height          =   315
            Left            =   1200
            TabIndex        =   3
            Top             =   80
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label LblAlmoxarifado 
            Alignment       =   1  'Right Justify
            Caption         =   "Almoxarifado:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   2
            Top             =   140
            Width           =   945
         End
      End
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   240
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
   Begin MSAdodcLib.Adodc DatCategoria 
      Height          =   330
      Left            =   3480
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
   Begin MSAdodcLib.Adodc DatMateriais 
      Height          =   330
      Left            =   6360
      Top             =   5520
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
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   120
      Top             =   5520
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
   Begin MSAdodcLib.Adodc DatCrOrigem 
      Height          =   330
      Left            =   2520
      Top             =   5520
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
End
Attribute VB_Name = "FrmRelEntrAnalitico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFT_ALMOXARIFADO As String
Private Sub CboAlmoxarifado_Change()
    If CboAlmoxarifado.Text <> "" Then
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = DatAlmoxarifado.Recordset.Fields("cere_cd_Estruturado")
        MskAlmoxarifado.Mask = pPCRmascara
        'recarrega CrOrigem
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
                  " AND cere_cd_Pcr <> '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "'"
        subConectarControleDadosNV DatCrOrigem, XGT_SQL, Estatico
        CboCrOrigem.BoundText = ""
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = ""
        MskCrOrigem.Mask = pPCRmascara
    Else
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = ""
        MskAlmoxarifado.Mask = pPCRmascara
        'recarrega CrOrigem
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa
        subConectarControleDadosNV DatCrOrigem, XGT_SQL, Estatico
        CboCrOrigem.BoundText = ""
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = ""
        MskCrOrigem.Mask = pPCRmascara
    End If
End Sub
Private Sub CboCategoria_Change()
    Dim XLI_NIVELCAT As Integer
    Dim XLT_NIVELCAT As String
    Dim XLT_NIVELMAT As String
    If CboCategoria.Text <> "" Then
        DatCategoria.Recordset.Bookmark = CboCategoria.SelectedItem
        MskCategoria.Mask = ""
        MskCategoria.Text = DatCategoria.Recordset.Fields("cate_cd_Estruturado")
        MskCategoria.Mask = pCategoriaMascara
        
        'carrega materiais da categoria
        XLI_NIVELCAT = 0
        For XGI_INDICE = 1 To DatCategoria.Recordset.Fields("cate_cd_UltNivel")
            XLI_NIVELCAT = XLI_NIVELCAT + 1
            XLI_NIVELCAT = InStr(XLI_NIVELCAT, DatCategoria.Recordset.Fields("cate_cd_Estruturado"), ".")
        Next
        If XLI_NIVELCAT <> 0 Then
            XLT_NIVELCAT = Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_NIVELCAT)
            If DatMateriais.Recordset.RecordCount > 0 Then
                XLT_NIVELMAT = Left(DatMateriais.Recordset.Fields("cate_cd_Estruturado"), XLI_NIVELCAT)
            End If
        Else
            XLT_NIVELCAT = DatCategoria.Recordset.Fields("cate_cd_Estruturado")
            If DatMateriais.Recordset.RecordCount > 0 Then
                XLT_NIVELMAT = DatMateriais.Recordset.Fields("cate_cd_Estruturado")
            End If
        End If
        If DatMateriais.Recordset.RecordCount > 0 Then
            If XLT_NIVELCAT <> XLT_NIVELMAT Then
                XGT_SQL = "SELECT * FROM ConsESTMateriasCombo WHERE cate_cd_Estruturado LIKE '" & _
                XLT_NIVELCAT & "%'" & _
                " ORDER BY mate_tx_NomeBase"
                subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
                CboMaterial.BoundText = ""
                MskMaterial.Mask = ""
                MskMaterial.Text = ""
                MskMaterial.Mask = "#####-#"
            End If
        Else
            XGT_SQL = "SELECT * FROM ConsESTMateriasCombo WHERE cate_cd_Estruturado LIKE '" & _
            XLT_NIVELCAT & "%'" & _
            " ORDER BY mate_tx_NomeBase"
            subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
            CboMaterial.BoundText = ""
            MskMaterial.Mask = ""
            MskMaterial.Text = ""
            MskMaterial.Mask = "#####-#"
        End If
    Else
        MskCategoria.Mask = ""
        MskCategoria.Text = ""
        MskCategoria.Mask = pCategoriaMascara
        
        'carrega materiais da categoria
        XGT_SQL = "SELECT * FROM ConsESTMateriasCombo ORDER BY mate_tx_NomeBase"
        subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
        CboMaterial.BoundText = ""
        MskMaterial.Mask = ""
        MskMaterial.Text = ""
        MskMaterial.Mask = "#####-#"
    End If
End Sub

Private Sub CboCrOrigem_Change()
    If CboCrOrigem.Text <> "" Then
        DatCrOrigem.Recordset.Bookmark = CboCrOrigem.SelectedItem
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = DatCrOrigem.Recordset.Fields("cere_cd_Estruturado")
        MskCrOrigem.Mask = pPCRmascara
        LblFornecedor.Enabled = False
        CboFornecedor.Enabled = False
        CmdLimpaFornecedor.Enabled = False
        ChkNormal.Enabled = False
        ChkNormal.Value = 0
        ChkDoado.Enabled = False
        ChkDoado.Value = 0
        ChkConsignado.Enabled = False
        ChkConsignado.Value = 0
    Else
        MskCrOrigem.Mask = ""
        MskCrOrigem.Text = ""
        MskCrOrigem.Mask = pPCRmascara
        LblFornecedor.Enabled = True
        CboFornecedor.Enabled = True
        CmdLimpaFornecedor.Enabled = True
        ChkNormal.Enabled = True
        ChkDoado.Enabled = True
        ChkConsignado.Enabled = True
    End If
End Sub
Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        CboCrOrigem.Enabled = False
        LblCrOrigem.Enabled = False
        MskCrOrigem.Enabled = False
        CmdLimpaCrOrigem.Enabled = False
        ChkDevolucao.Enabled = False
        ChkDevolucao.Value = 0
        ChkTransferencia.Enabled = False
        ChkTransferencia.Value = 0
        ChkInventario.Enabled = False
        ChkInventario.Value = 0
    Else
        CboCrOrigem.Enabled = True
        LblCrOrigem.Enabled = True
        MskCrOrigem.Enabled = True
        CmdLimpaCrOrigem.Enabled = True
        ChkDevolucao.Enabled = True
        ChkTransferencia.Enabled = True
        ChkInventario.Enabled = True
    End If
End Sub

Private Sub CboIndexador_Change()
If Not IsNull(CboIndexador.SelectedItem) Then
    DatIndexador.Recordset.Bookmark = CboIndexador.SelectedItem
End If
End Sub

Private Sub CboMaterial_Change()
    If CboMaterial.Text <> "" Then
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        MskMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
        CboCategoria.BoundText = DatMateriais.Recordset.Fields("cate_cd_Estruturado")
    Else
        MskMaterial.PromptInclude = False
        MskMaterial.Text = ""
        MskMaterial.PromptInclude = True
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    'variaveis
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String
    
    Dim XLT_TEXTONATUREZ    As String
    Dim XLT_FILTRNATUREZ    As String
    
    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Dim XLT_FILTRDESCMAT    As String
    
    Dim XLT_TEXTOFORCROR    As String
    Dim XLT_FILTRFORCROR    As String
    Dim XLT_TIPOFORNCROR    As String
    
    Dim XLT_CONSULTA        As String
    
    Dim XLL_CODMOEDA        As Long
    Screen.MousePointer = vbHourglass
    
    If ChkNormal.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkConsignado.Value = 0 And _
       ChkFatura.Value = 0 And _
       ChkDevolucao.Value = 0 And _
       ChkTransferencia.Value = 0 And _
       ChkInventario.Value = 0 Then
        MsgBox "Seleciona pelo menos uma Natureza de Operação", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If
        
    'SELECIONA A CONSULTA
    'If FunTipoMoeda() = "D" Then
    XLL_CODMOEDA = 0
    XLT_CONSULTA = "ConsESTRelEntradaSM"
    If CboIndexador.Text <> "" Then
        XLL_CODMOEDA = 1
        XLT_CONSULTA = "ConsESTRelEntradaNVDia"
        If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "D" Then
          XLT_CONSULTA = "ConsESTRelEntradaNVDia"
        Else
          If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "M" Then
            XLT_CONSULTA = "ConsESTRelEntradaNV"
          End If
        End If
    End If
    
    'testa se tem valor indexado ou é moeda padrão
    If CboIndexador.Text <> "" Then
      XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
    End If
    
    'CONSTRUÇÃO DA QUERY
    If CboIndexador.Text <> "" Then
      XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa=" & PCodEmpresa & ") And (moed_cd_CodMoeda = " & XLL_CODMOEDA & ")"
    Else
      XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa=" & PCodEmpresa & ")"
    End If
        
    'PERIODO
    XLT_FILTRPERIODO = ""
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/YY") & _
                            " a " & Format(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
                           
    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"
        
    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
        
    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""
        
    End If
    
    'NATUREZA
    XLT_FILTRNATUREZ = ""
    If ChkNormal.Value = 1 Then
        XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".Natoperacao IN ('1'"
        XLT_TEXTONATUREZ = ChkNormal.Caption
    End If
    
    If ChkDoado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('2'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'2'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkDoado.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkDoado.Caption
        End If
    End If
    
    If ChkConsignado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('3'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'3'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkConsignado.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkConsignado.Caption
        End If
    End If
    
    If ChkFatura.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('7'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'7'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkFatura.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkFatura.Caption
        End If
    End If
    
    If ChkDevolucao.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('4'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'4'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkDevolucao.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkDevolucao.Caption
        End If
    End If
    
    If ChkTransferencia.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('5'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'5'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkTransferencia.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkTransferencia.Caption
        End If
    End If
        
    If ChkInventario.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".Natoperacao IN ('0'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'0'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkInventario.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkInventario.Caption
        End If
    End If
    
    XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ")) "
    
    If ChkNormal.Value = 1 And _
        ChkDoado.Value = 1 And _
        ChkConsignado.Value = 1 And _
        ChkFatura.Value = 1 And _
        ChkDevolucao.Value = 1 And _
        ChkTransferencia.Value = 1 And _
        ChkInventario.Value = 1 Then
        XLT_TEXTONATUREZ = "Geral"
    End If
    
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
        XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".CodPCRDestino = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
    Else
        XLT_TEXTOALMOXAR = ""
        XLT_FILTRALMOXAR = ""
    End If
    
    'categoria
    If CboCategoria.BoundText <> "" Then
        XLI_POSICAONIVEL = 1
        For XGI_INDICE = 1 To DatCategoria.Recordset.Fields("cate_cd_UltNivel")
            XLI_POSICAONIVEL = InStr(XLI_POSICAONIVEL, DatCategoria.Recordset.Fields("cate_cd_Estruturado"), ".")
            If XLI_POSICAONIVEL <> 0 Then
                XLT_CODESTRUTURA = Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_POSICAONIVEL)
            Else
                XLT_CODESTRUTURA = DatCategoria.Recordset.Fields("cate_cd_Estruturado")
            End If
            XLI_POSICAONIVEL = XLI_POSICAONIVEL + 1
        Next
        XLT_TEXTOCATEGOR = "Categoria: " & CboCategoria.Text
        XLT_FILTRCATEGOR = " AND (LEFT(" & XLT_CONSULTA & ".cate_cd_Estruturado," & Len(XLT_CODESTRUTURA) & _
                           ") = '" & XLT_CODESTRUTURA & "')"
    Else
        XLT_TEXTOCATEGOR = "Categoria: Geral"
        XLT_FILTRCATEGOR = ""
    End If
    
    'Material
    If CboMaterial.BoundText <> "" Then
        XLT_FILTRMATERIA = " AND (" & XLT_CONSULTA & ".mate_cd_Reduzido=" & DatMateriais.Recordset.Fields("mate_cd_Reduzido") & ")"
        If InStr(CboMaterial.Text, Chr(34)) <> 0 Then
            XLT_TEXTOMATERIA = "Material: " & Mid(CboMaterial.Text, 1, (InStr(CboMaterial.Text, Chr(34)) - 1)) & "''" & Mid(CboMaterial.Text, (InStr(CboMaterial.Text, Chr(34)) + 1), Len(CboMaterial.Text)) '07/07/09 - Patrícia. Substitui o caracter "" por '' na descrição do Material.
        Else
            XLT_TEXTOMATERIA = "Material: " & CboMaterial.Text
        End If
    Else
        XLT_FILTRMATERIA = ""
        XLT_TEXTOMATERIA = "Material: Geral"
    End If
    
    'FORNECEDOR/CRORIGEM
    If CboFornecedor.Enabled Then
        If CboFornecedor.BoundText <> "" Then
            XLT_FILTRFORCROR = " AND (" & XLT_CONSULTA & ".focl_cd_FornCli=" & DatFornecedor.Recordset.Fields("focl_cd_FornCli") & ")"
            XLT_TEXTOFORCROR = "Fornecedor: " & CboFornecedor.Text
            XLT_TIPOFORNCROR = "F"
        Else
            XLT_FILTRFORCROR = ""
            XLT_TEXTOFORCROR = "Fornecedor/C.C. Origem: Geral"
            XLT_TIPOFORNCROR = "G"
        End If
    Else
        If CboCrOrigem.BoundText <> "" Then
            XLT_FILTRFORCROR = " AND (" & XLT_CONSULTA & ".cere_cd_Pcr='" & DatCrOrigem.Recordset.Fields("cere_cd_Pcr") & "')"
            XLT_TEXTOFORCROR = "C.C Origem: " & CboCrOrigem.Text
            XLT_TIPOFORNCROR = "C"
        Else
            XLT_FILTRFORCROR = ""
            XLT_TEXTOFORCROR = "Fornecedor/C.C. Origem: Geral"
            XLT_TIPOFORNCROR = "G"
        End If
    End If
    
    'CRIA query relatorio
    XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRNATUREZ & _
              XLT_FILTRALMOXAR & XLT_FILTRCATEGOR & XLT_FILTRMATERIA & _
              XLT_FILTRFORCROR
    
    'NOME DO MATERIAL
    If OptBasico.Value = True Then
        XGT_SQL = XGT_SQL & " ORDER BY NatOperacao, Data, mate_tx_NomeBase"
    Else
        XGT_SQL = XGT_SQL & " ORDER BY NatOperacao, Data, mate_tx_NomeGenerico"
    End If
    
    'abre query
    SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico
        
    If XGO_QUERYREL.RecordCount = 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "Não Existem Registros com os Filtros Selecionados", vbCritical + vbApplicationModal, "ATENÇÃO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico

    'abre query da Categoria
    XGT_SQL = "SELECT * FROM ConsGENCategorias"
    SubQOpenRecordset XGO_QUERYCAT, XGT_SQL, Estatico
    
    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Relatório de Entrada de Materiais - Analítico por Período"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelEntrAnalitico2.rpt", 1)
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1
    
    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)
    
    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)
    
    'Natureza
    XGR_RELATORIO.FormulaFields.GetItemByName("Naturezas").Text = Chr(34) & "Natureza da Operação: " & XLT_TEXTONATUREZ & Chr(34)
    
    'Almoxarifado
    If FunNulo(XLT_TEXTOALMOXAR) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)
    End If
    
    'Categoria
    XGR_RELATORIO.FormulaFields.GetItemByName("Categoria").Text = Chr(34) & XLT_TEXTOCATEGOR & Chr(34)
    
    'Matertial
    XGR_RELATORIO.FormulaFields.GetItemByName("Material").Text = Chr(34) & XLT_TEXTOMATERIA & Chr(34)
    
    'Fornecedor/C.C.Orgiem
    XGR_RELATORIO.FormulaFields.GetItemByName("FornCrOrigem").Text = Chr(34) & XLT_TEXTOFORCROR & Chr(34)
    XGR_RELATORIO.FormulaFields.GetItemByName("FornCrOrigemTipo").Text = Chr(34) & XLT_TIPOFORNCROR & Chr(34)

    'nome do material
    If OptBasico.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("TipoDescMat").Text = Chr(34) & "B" & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("TipoDescMat").Text = Chr(34) & "G" & Chr(34)
    End If
 
    'Valor Indexado
    If CboIndexador.Text <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & DatIndexador.Recordset.Fields("moed_tx_Descricao") & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If

    'subtotal
    If OptSubTotalSim.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "S" & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "N" & Chr(34)
    End If
    
    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    
    'apresenta relatorio
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""

    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub
Private Sub CmdLimpaCrOrigem_Click()
    CboCrOrigem.BoundText = ""
End Sub
Private Sub CmdLimpaFornecedor_Click()
    CboFornecedor.BoundText = ""
End Sub
Private Sub cmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub

Private Sub CmdLimparIndexador_Click()
CboIndexador.Text = ""
CboIndexador.BoundText = ""
End Sub

Private Sub CmdLimpCategoria_Click()
    CboCategoria.BoundText = ""
End Sub
Private Sub CmdTodasNaturezas_Click()
    If ChkNormal.Enabled Then
        ChkNormal.Value = 1
    End If
    If ChkDoado.Enabled Then
        ChkDoado.Value = 1
    End If
    If ChkConsignado.Enabled Then
        ChkConsignado.Value = 1
    End If
    If ChkFatura.Enabled Then
        ChkFatura.Value = 1
    End If
    If ChkDevolucao.Enabled Then
        ChkDevolucao.Value = 1
    End If
    If ChkTransferencia.Enabled Then
        ChkTransferencia.Value = 1
    End If
    If ChkInventario.Enabled Then
        ChkInventario.Value = 1
    End If
End Sub
Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    Set Formulario = FrmRelEntrAnalitico
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
End Sub
Private Sub Form_Load()
    
    Set Formulario = FrmRelEntrAnalitico
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico

    'PEGA O ALMOXARIFADO CENTRAL
    DatAlmoxarifado.Recordset.Filter = "cere_bl_AlmoxCentral='S'"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_estruturado
    DatAlmoxarifado.Recordset.Filter = ""
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'carrega categorias
    XGT_SQL = "SELECT * FROM ConsGENCatCombo ORDER BY cate_cd_Estruturado"
    subConectarControleDadosNV DatCategoria, XGT_SQL, Estatico
    CboCategoria.BoundText = ""
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
    
    'carrega materiais da categoria
    XGT_SQL = "SELECT * FROM ConsESTMateriasCombo ORDER BY mate_tx_NomeGenerico"
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    CboMaterial.BoundText = ""
    MskMaterial.Mask = ""
    MskMaterial.Text = ""
    MskMaterial.Mask = "#####-#"

    'carrega Fornecedor
    XGT_SQL = "SELECT DISTINCT F.* FROM FornClientes F " & _
              "WHERE F.focl_tx_Classe = 'F' AND " & _
              "      (F.focl_tx_Tipo = '3' or F.focl_tx_Tipo = '4')" & _
              " ORDER BY focl_tx_Fantasia"
    subConectarControleDadosNV DatFornecedor, XGT_SQL, Estatico
    CboFornecedor.BoundText = ""
    
    'carrega CrOrigem
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatCrOrigem, XGT_SQL, Estatico
    CboCrOrigem.BoundText = ""
    MskCrOrigem.Mask = ""
    MskCrOrigem.Text = ""
    MskCrOrigem.Mask = pPCRmascara
    
    'data
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
    'Carrega Indedxadores
    XGT_SQL = "SELECT * FROM Moedas"
    subConectarControleDadosNV DatIndexador, XGT_SQL, Estatico
    


              
End Sub
Private Sub MskAlmoxarifado_GotFocus()
    subSelecionaMSK MskAlmoxarifado
End Sub
Private Sub MskAlmoxarifado_LostFocus()
    'MskAlmoxarifado.PromptInclude = False
    If Len(Trim(MskAlmoxarifado.Text)) <> 0 Then
        'MskAlmoxarifado.Text = Format(MskAlmoxarifado.Text, Replace(pPCRmascara, "9", "0"))
        'MskAlmoxarifado.PromptInclude = True
        CboAlmoxarifado.BoundText = MskAlmoxarifado.Text
        If CboAlmoxarifado.Text = "" Then
            MsgBox "Não existe Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskAlmoxarifado.PromptInclude = True
End Sub



Private Sub MskCategoria_GotFocus()
    subSelecionaMSK MskCategoria
End Sub

Private Sub MskCategoria_LostFocus()
    MskCategoria.PromptInclude = False
    If Len(Trim(MskCategoria.Text)) <> 0 Then
        MskCategoria.PromptInclude = True
        CboCategoria.BoundText = MskCategoria.Text
        If CboCategoria.Text = "" Then
            MsgBox "Não existe Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskCategoria.PromptInclude = True
End Sub


Private Sub MskCrOrigem_GotFocus()
    subSelecionaMSK MskCrOrigem
End Sub


Private Sub MskCrOrigem_LostFocus()
    MskCrOrigem.PromptInclude = False
    If Len(Trim(MskCrOrigem.Text)) <> 0 Then
        MskCrOrigem.Text = Format(MskCrOrigem.Text, Replace(pPCRmascara, "9", "0"))
        MskCrOrigem.PromptInclude = True
        CboCrOrigem.BoundText = MskCrOrigem.Text
        If CboCrOrigem.Text = "" Then
            MsgBox "Não existe Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskCrOrigem.PromptInclude = True
End Sub


Private Sub mskMaterial_GotFocus()
    subSelecionaMSK MskMaterial
End Sub


Private Sub mskMaterial_LostFocus()
    MskMaterial.PromptInclude = False
    If Len(Trim(MskMaterial.Text)) <> 0 Then
        MskMaterial.Text = Format(MskMaterial.Text, "00000\-0")
        MskMaterial.PromptInclude = True
        If Right(MskMaterial.Text, 1) = FunDigMaterial(Left(MskMaterial.Text, 5)) Then
            CboMaterial.BoundText = CLng(Left(MskMaterial.Text, 5))
            If CboMaterial.Text = "" Then
                MsgBox "Não existe Material com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            End If
        Else
            MsgBox "Digito do Material esta Incorreto", vbInformation + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskMaterial.PromptInclude = True
End Sub


