VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelSaidAnaliticoData 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Saída de Materiais"
   ClientHeight    =   5100
   ClientLeft      =   1485
   ClientTop       =   2145
   ClientWidth     =   8865
   Icon            =   "FrmRelSaidAnaliticoData.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5100
   ScaleWidth      =   8865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraPrincipal 
      Height          =   4575
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      Begin VB.Frame FraValores 
         Caption         =   "Indexador"
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   3960
         TabIndex        =   46
         Top             =   3165
         Width           =   2535
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":2AFA
            Height          =   315
            Left            =   120
            TabIndex        =   47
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
            TabIndex        =   48
            Top             =   240
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":2B15
            Picture         =   "FrmRelSaidAnaliticoData.frx":2F67
         End
      End
      Begin VB.Frame FraNaturezaMaterial 
         Caption         =   " Natureza do Material "
         ForeColor       =   &H00000000&
         Height          =   1270
         Left            =   6555
         TabIndex        =   37
         Top             =   3180
         Width           =   1860
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignado"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   40
            Top             =   930
            Width           =   1485
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doado"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   607
            Width           =   1485
         End
         Begin VB.CheckBox ChkComprado 
            Caption         =   "Comprado"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   38
            Top             =   285
            Value           =   1  'Checked
            Width           =   1485
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   3960
         TabIndex        =   32
         Top             =   2520
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   34
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   60948481
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   36
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   60948481
            CurrentDate     =   37426
         End
         Begin VB.Label LblFim 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Fim:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2400
            TabIndex        =   35
            Top             =   260
            Width           =   315
         End
         Begin VB.Label LblInicio 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   33
            Top             =   260
            Width           =   465
         End
      End
      Begin VB.Frame FraNatureza 
         Caption         =   " Natureza da Operação "
         ForeColor       =   &H00000000&
         Height          =   1320
         Left            =   120
         TabIndex        =   23
         Top             =   2520
         Width           =   3675
         Begin VB.CheckBox ChkInventario 
            Caption         =   "Ajuste de Inventário"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   960
            Width           =   1815
         End
         Begin VB.CheckBox ChkAplSimples 
            Caption         =   "Consumo"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   2055
         End
         Begin VB.CheckBox ChkTransferencia 
            Caption         =   "Transferência de Estoque"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   480
            Width           =   2295
         End
         Begin VB.CheckBox ChkDevFornecedor 
            Caption         =   "Devolução para Fornecedor"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   26
            Top             =   720
            Width           =   2415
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
            TabIndex        =   28
            Top             =   840
            Width           =   855
         End
      End
      Begin VB.Frame FraApresentaTotal 
         Caption         =   " Apresenta Sub Total "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   3960
         TabIndex        =   41
         Top             =   3840
         Width           =   2535
         Begin VB.OptionButton OptSubTotalSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   525
            TabIndex        =   42
            Top             =   195
            Width           =   735
         End
         Begin VB.OptionButton OptSubTotalNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1470
            TabIndex        =   43
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.Frame FraNomeMaterial 
         Caption         =   "Apresenta a Descrição do Material Por: "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   120
         TabIndex        =   29
         Top             =   3850
         Width           =   3675
         Begin VB.OptionButton OptGenerico 
            Caption         =   "Nome Generico"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1920
            TabIndex        =   31
            Top             =   200
            Value           =   -1  'True
            Width           =   1455
         End
         Begin VB.OptionButton OptBasico 
            Caption         =   "Identificação"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   30
            Top             =   200
            Width           =   1455
         End
      End
      Begin Threed.SSPanel PanOrigem 
         Height          =   840
         Left            =   120
         TabIndex        =   15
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
            TabIndex        =   18
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":3079
            Picture         =   "FrmRelSaidAnaliticoData.frx":34CB
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":35DD
            Height          =   315
            Left            =   1440
            TabIndex        =   17
            Top             =   75
            Width           =   6255
            _ExtentX        =   11033
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_Fantasia"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimpaCrDestino 
            Height          =   315
            Left            =   7800
            TabIndex        =   22
            Top             =   450
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":35F9
            Picture         =   "FrmRelSaidAnaliticoData.frx":3A4B
         End
         Begin MSDataListLib.DataCombo CboCrDestino 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":3B5D
            Height          =   315
            Left            =   2640
            TabIndex        =   21
            Top             =   450
            Width           =   5055
            _ExtentX        =   8916
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "cere_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskCrDestino 
            Height          =   315
            Left            =   1440
            TabIndex        =   20
            Top             =   450
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label LblFornecedor 
            Alignment       =   1  'Right Justify
            Caption         =   "Fornecedor:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   16
            Top             =   140
            Width           =   1185
         End
         Begin VB.Label LblCrDestino 
            Alignment       =   1  'Right Justify
            Caption         =   "C. C. Destino:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   480
            Width           =   1185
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
         Begin Threed.SSCommand cmdLimpaNivel 
            Height          =   315
            Left            =   7800
            TabIndex        =   51
            Top             =   405
            Visible         =   0   'False
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":3B78
            Picture         =   "FrmRelSaidAnaliticoData.frx":3FCA
         End
         Begin MSDataListLib.DataCombo CboNivel 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":40DC
            Height          =   330
            Left            =   1200
            TabIndex        =   52
            Top             =   405
            Visible         =   0   'False
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "cate_cd_UltNivel"
            BoundColumn     =   "cate_cd_UltNivel"
            Text            =   "CboNivel"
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
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":40F3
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
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":410E
            Picture         =   "FrmRelSaidAnaliticoData.frx":4560
         End
         Begin MSDataListLib.DataCombo CboMaterial 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":4672
            Height          =   330
            Left            =   2160
            TabIndex        =   13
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
            TabIndex        =   14
            Top             =   450
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":468D
            Picture         =   "FrmRelSaidAnaliticoData.frx":4ADF
         End
         Begin MSMask.MaskEdBox MskMaterial 
            Height          =   315
            Left            =   1200
            TabIndex        =   12
            Top             =   450
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   7
            Mask            =   "#####-#"
            PromptChar      =   " "
         End
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nível:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   53
            Top             =   465
            Visible         =   0   'False
            Width           =   435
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
            MouseIcon       =   "FrmRelSaidAnaliticoData.frx":4BF1
            Picture         =   "FrmRelSaidAnaliticoData.frx":5043
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelSaidAnaliticoData.frx":5155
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
      TabIndex        =   45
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
      TabIndex        =   44
      Top             =   4680
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   120
      Top             =   5160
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
      Top             =   6240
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
   Begin MSAdodcLib.Adodc DatCrDestino 
      Height          =   330
      Left            =   120
      Top             =   6600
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
   Begin MSAdodcLib.Adodc DatIndexador 
      Height          =   330
      Left            =   90
      Top             =   4710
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
   Begin MSAdodcLib.Adodc DatNivel 
      Height          =   330
      Left            =   2415
      Top             =   5175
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
      Caption         =   "DatNivel"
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
   Begin VB.Label LblCAT 
      Caption         =   "CAT"
      Height          =   390
      Left            =   3510
      TabIndex        =   50
      Top             =   4680
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Label LblTipo 
      Caption         =   "TIPO"
      Height          =   390
      Left            =   2910
      TabIndex        =   49
      Top             =   4665
      Visible         =   0   'False
      Width           =   555
   End
End
Attribute VB_Name = "FrmRelSaidAnaliticoData"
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
        'recarrega CrDestino
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
                  " AND cere_cd_Pcr <> '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "'"
        subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
        CboCrDestino.BoundText = ""
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
    Else
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = ""
        MskAlmoxarifado.Mask = pPCRmascara
        'recarrega CrDestino
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa
        subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
        CboCrDestino.BoundText = ""
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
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
        'Relatório por Categoria
        CboNivel.BoundText = DatCategoria.Recordset.Fields("cate_cd_UltNivel")
        CboNivel.Enabled = False
        cmdLimpaNivel.Enabled = False
        LblNivel.Enabled = False
        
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
        CboNivel.BoundText = ""
        CboNivel.Enabled = True
        cmdLimpaNivel.Enabled = True
        LblNivel.Enabled = True
    End If
End Sub
Private Sub CboCrDestino_Change()
    If CboCrDestino.Text <> "" Then
        DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
        MskCrDestino.Mask = ""
        MskCrDestino.Text = DatCrDestino.Recordset.Fields("cere_cd_Estruturado")
        MskCrDestino.Mask = pPCRmascara
        LblFornecedor.Enabled = False
        CboFornecedor.Enabled = False
        CmdLimpaFornecedor.Enabled = False
        ChkDevFornecedor.Enabled = False
        ChkDevFornecedor.Value = 0
    Else
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
        LblFornecedor.Enabled = True
        CboFornecedor.Enabled = True
        CmdLimpaFornecedor.Enabled = True
        ChkDevFornecedor.Enabled = True
    End If
End Sub
Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        CboCrDestino.Enabled = False
        LblCrDestino.Enabled = False
        MskCrDestino.Enabled = False
        CmdLimpaCrDestino.Enabled = False
        ChkTransferencia.Enabled = False
        ChkTransferencia.Value = 0
        ChkDevFornecedor.Value = 1
        ChkAplSimples.Enabled = False
        ChkAplSimples.Value = 0
        ChkInventario.Enabled = False
        ChkInventario.Value = 0
    Else
        CboCrDestino.Enabled = True
        LblCrDestino.Enabled = True
        MskCrDestino.Enabled = True
        CmdLimpaCrDestino.Enabled = True
        ChkTransferencia.Enabled = True
        ChkAplSimples.Enabled = True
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
    
    Dim XLT_TEXTONATMATE    As String
    Dim XLT_FILTRNATMATE    As String
    
    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_FILTRFORCRDE    As String
    Dim XLT_TEXTOFORCRDE    As String
    Dim XLT_TIPOFORNCRDE    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    Dim XLO_CATEGORIA       As Object
    Dim XLI_TAMANHO         As Integer
    
    Dim XLT_TEXTONIVEL      As String
    Dim XLT_FILTRNIVEL      As String
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Dim XLT_CONSULTA        As String
    Dim XLL_CODMOEDA        As Long
    
    If ChkTransferencia.Value = 0 And _
       ChkDevFornecedor.Value = 0 And _
       ChkAplSimples.Value = 0 And _
       ChkInventario.Value = 0 Then
        MsgBox "Seleciona pelo menos uma Natureza da Operação", vbCritical + vbApplicationModal, _
        "ATENÇÃO"
        Exit Sub
    End If
    
    If ChkComprado.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkConsignado.Value = 0 Then
        MsgBox "Seleciona pelo menos uma Natureza do Material", vbCritical + vbApplicationModal, _
        "ATENÇÃO"
        Exit Sub
    End If
    
    'categoria
    If LblTipo = "SCAT" Then
        If CboCategoria.BoundText <> "" Then
            XLT_FILTRCATEGOR = ""
            XLI_TAMANHO = Len(Trim(MskCategoria.Text))
            XLI_POSICAONIVEL = 0
            For XGI_INDICE = 1 To CboNivel.BoundText
                XLI_POSICAONIVEL = InStr(XLI_POSICAONIVEL + 1, DatCategoria.Recordset.Fields("cate_cd_Estruturado"), ".")
                XLT_CODESTRUTURA = Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_POSICAONIVEL)
                XGT_SQL = "SELECT * FROM Categorias WHERE (LEFT(cate_cd_Estruturado," & Len(XLT_CODESTRUTURA) & _
                               ") = '" & XLT_CODESTRUTURA & "') AND (cate_cd_UltNivel=" & XGI_INDICE & ")"
                SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
                If XLT_FILTRCATEGOR = "" Then
                    XLT_FILTRCATEGOR = " AND (LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & _
                    XLI_TAMANHO & ")='" & Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
                Else
                    XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & _
                    " OR LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & XLI_TAMANHO & ")='" & _
                    Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
                End If
                XLO_CATEGORIA.Close
            Next
            XLT_TEXTOCATEGOR = "Categoria: " & CboCategoria.Text
            XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & ")"
        Else
            XLT_TEXTOCATEGOR = "Categoria: Geral"
            XLT_FILTRCATEGOR = ""
        End If
        
        If CboNivel.BoundText <> "" Then
            XLT_FILTRNIVEL = " AND ConsESTRelCategoria.cate_cd_UltNivel <=" & CboNivel.BoundText
            XLT_TEXTONIVEL = "Até o Nível: " & Trim(Str(CboNivel.BoundText))
        Else
            XLT_FILTRNIVEL = ""
            XLT_TEXTONIVEL = "Todos os Níveis"
        End If
        
        'cria A QUERY categoria
        XGT_SQL = _
          "SELECT cate_tx_descricao, " & _
          "  cate_cd_estruturado, " & _
          "  cate_cd_ultnivel, " & _
          "  cate_nr_tamnivel, " & _
          "  empr_cd_empresa " & _
          "FROM ConsESTRelCategoria " & _
          "WHERE empr_cd_empresa = " & PCodEmpresa & XLT_FILTRCATEGOR & XLT_FILTRNIVEL & " " & _
          "GROUP BY " & _
          "  cate_tx_descricao, " & _
          "  cate_cd_estruturado, " & _
          "  cate_cd_ultnivel, " & _
          "  cate_nr_tamnivel, " & _
          "  empr_cd_empresa " & _
          "ORDER BY cate_cd_estruturado"
    '    XGT_SQL = XGT_SQL & XLT_FILTRCATEGOR & XLT_FILTRNIVEL
        
        'abre a query
        SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico
    End If
    'SELECIONA A CONSULTA
    XLL_CODMOEDA = 0
    If LblCAT = "A" Then
        XLT_CONSULTA = "ConsESTRelSaidAnaliticoSM"
        If CboIndexador.Text <> "" Then
            If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "D" Then
              XLT_CONSULTA = "ConsESTRelSaidAnaliticoDia"
            Else
              If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "M" Then
                XLT_CONSULTA = "ConsESTRelSaidAnaliticoMes"
              End If
            End If
            XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
        End If
    Else
        XLT_CONSULTA = "ConsESTRelSaidResumoSM"
        If CboIndexador.Text <> "" Then
            If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "D" Then
              XLT_CONSULTA = "ConsESTRelSaidResumoDia"
            Else
              If DatIndexador.Recordset.Fields("moed_tx_indexacao") = "M" Then
                XLT_CONSULTA = "ConsESTRelSaidResumoMes"
              End If
            End If
            XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
        End If
    End If
    
    'CONSTRUÇÃO DA QUERY
    If CboIndexador.Text <> "" Then
      XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa=" & PCodEmpresa & ") And (moed_cd_CodMoeda = " & XLL_CODMOEDA & ")"
    Else
      XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa=" & PCodEmpresa & ")"
    End If
    
    'PERIODO
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/YY") & _
                            " a " & Format(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".sama_dt_Saida >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".sama_dt_Saida <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".sama_dt_Saida >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".sama_dt_Saida <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""
    End If
    
    'NATUREZA da Operação
    XLT_FILTRNATUREZ = ""
    If ChkTransferencia.Value = 1 Then
        XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".sama_cd_NaturezaDocumento IN ('1'"
        XLT_TEXTONATUREZ = ChkTransferencia.Caption
    End If
    If ChkDevFornecedor.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".sama_cd_NaturezaDocumento IN ('2'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'2'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkDevFornecedor.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkDevFornecedor.Caption
        End If
    End If
    
    If ChkAplSimples.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".sama_cd_NaturezaDocumento IN ('4'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'4'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkAplSimples.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkAplSimples.Caption
        End If
    End If
    If ChkInventario.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".sama_cd_NaturezaDocumento IN ('0'"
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
    If ChkTransferencia.Value = 1 And _
        ChkDevFornecedor.Value = 1 And _
        ChkAplSimples.Value = 1 And _
        ChkInventario.Value = 1 Then
        XLT_TEXTONATUREZ = "Geral"
    End If
    
    'NATUREZA DO MATERIAL
    XLT_FILTRNATMATE = ""
    If ChkComprado.Value = 1 Then
        XLT_FILTRNATMATE = " AND (" & XLT_CONSULTA & ".itsa_cd_NaturezaItem IN ('N'"
        XLT_TEXTONATMATE = ChkComprado.Caption
    End If
    If ChkDoado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATMATE)) = 0 Then
            XLT_FILTRNATMATE = " AND (" & XLT_CONSULTA & ".itsa_cd_NaturezaItem IN ('D'"
        Else
            XLT_FILTRNATMATE = XLT_FILTRNATMATE & ",'D'"
        End If
        If Len(Trim(XLT_TEXTONATMATE)) = 0 Then
            XLT_TEXTONATMATE = ChkDoado.Caption
        Else
            XLT_TEXTONATMATE = XLT_TEXTONATMATE & ", " & ChkDoado.Caption
        End If
    End If
    If ChkConsignado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATMATE)) = 0 Then
            XLT_FILTRNATMATE = " AND (" & XLT_CONSULTA & ".itsa_cd_NaturezaItem IN ('C'"
        Else
            XLT_FILTRNATMATE = XLT_FILTRNATMATE & ",'C'"
        End If
        If Len(Trim(XLT_TEXTONATMATE)) = 0 Then
            XLT_TEXTONATMATE = ChkConsignado.Caption
        Else
            XLT_TEXTONATMATE = XLT_TEXTONATMATE & ", " & ChkConsignado.Caption
        End If
    End If
    XLT_FILTRNATMATE = XLT_FILTRNATMATE & ")) "
    If ChkComprado.Value = 1 And _
        ChkDoado.Value = 1 And _
        ChkConsignado.Value = 1 Then
        XLT_TEXTONATMATE = "Natureza do Material: Geral"
    Else
        XLT_TEXTONATMATE = "Natureza do Material: " & XLT_TEXTONATMATE
    End If
    
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".cere_cd_PCrOrigem = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
    Else
        XLT_FILTRALMOXAR = ""
        XLT_TEXTOALMOXAR = ""
    End If
    
    'fornecedor/CrDestino
    If CboFornecedor.Enabled Then
        If CboFornecedor.BoundText <> "" Then
            XLT_FILTRFORCRDE = " AND (" & XLT_CONSULTA & ".focl_cd_FornCli=" & DatFornecedor.Recordset.Fields("focl_cd_FornCli") & ")"
            XLT_TEXTOFORCRDE = "Fornecedor: " & CboFornecedor.Text
            XLT_TIPOFORNCRDE = "F"
        Else
            XLT_FILTRFORCRDE = ""
            XLT_TEXTOFORCRDE = "Fornecedor/C.C. Destino: Geral"
            XLT_TIPOFORNCRDE = "G"
        End If
    Else
        If CboCrDestino.BoundText <> "" Then
            XLT_FILTRFORCRDE = " AND (" & XLT_CONSULTA & ".cere_cd_PCrDestino='" & DatCrDestino.Recordset.Fields("cere_cd_Pcr") & "')"
            XLT_TEXTOFORCRDE = "C.C Destino: " & CboCrDestino.Text
            XLT_TIPOFORNCRDE = "C"
        Else
            XLT_FILTRFORCRDE = ""
            XLT_TEXTOFORCRDE = "Fornecedor/C.C. Destino: Geral"
            XLT_TIPOFORNCRDE = "G"
        End If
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
        XLT_FILTRCATEGOR = " AND (LEFT(" & XLT_CONSULTA & ".cate_cd_Estruturado," & Len(XLT_CODESTRUTURA) & _
                           ") = '" & XLT_CODESTRUTURA & "')"
        XLT_TEXTOCATEGOR = "Categoria: " & CboCategoria.Text
    Else
        XLT_FILTRCATEGOR = ""
        XLT_TEXTOCATEGOR = "Categoria: Geral"
    End If
    
    'Material
    If CboMaterial.BoundText <> "" Then
        XLT_FILTRMATERIA = " AND (" & XLT_CONSULTA & ".mate_cd_Reduzido=" & DatMateriais.Recordset.Fields("mate_cd_Reduzido") & ")"
        If InStr(CboMaterial.Text, Chr(34)) <> 0 Then
            XLT_TEXTOMATERIA = "Material: " & Mid(CboMaterial.Text, 1, (InStr(CboMaterial.Text, Chr(34)) - 1)) & "''" & Mid(CboMaterial.Text, (InStr(CboMaterial.Text, Chr(34)) + 1), Len(CboMaterial.Text)) '08/07/09 - Patrícia. Substitui o caracter "" por '' na descrição do Material.
        Else
            XLT_TEXTOMATERIA = "Material: " & CboMaterial.Text
        End If
    Else
        XLT_FILTRMATERIA = ""
        XLT_TEXTOMATERIA = "Material: Geral"
    End If
    
    Screen.MousePointer = vbHourglass
    
    'monta query relatorio
    If LblTipo.Caption = "SCAT" Then
        XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRNATUREZ & XLT_FILTRALMOXAR & XLT_FILTRNATMATE & XLT_FILTRFORCRDE
    Else
        XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRNATUREZ & XLT_FILTRCATEGOR & _
              XLT_FILTRCATEGOR & XLT_FILTRMATERIA & XLT_FILTRFORCRDE & XLT_FILTRNATMATE & XLT_FILTRALMOXAR
    End If
              
    'NOME DO MATERIAL
    If LblTipo.Caption <> "SCAT" Then
        If OptBasico.Value = True Then
            XGT_SQL = XGT_SQL & " ORDER BY sama_cd_NaturezaDocumento, sama_dt_Saida, mate_tx_NomeBase, itsa_cd_NaturezaItem Desc"
        Else
            XGT_SQL = XGT_SQL & " ORDER BY sama_cd_NaturezaDocumento, sama_dt_Saida, mate_tx_NomeGenerico, itsa_cd_NaturezaItem Desc"
        End If
    End If
    
    If LblTipo.Caption = "SCAT" And LblCAT.Caption = "S" Then
        SubQOpenRecordset XGO_QUERYSAI, XGT_SQL, Estatico
    Else
        SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico
    End If
        
    If XGO_QUERYREL.RecordCount = 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "Não Existem Registros com os Filtros Selecionados", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If
    
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico
    
    'ABRE O RELATORIO
    If LblTipo.Caption = "P" Then
        FrmVisRelatorios.Caption = "Relatório de Saída de Materiais - Analítico por Período"
        Set XGR_APLICACAO = New CRAXDRT.Application
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidAnaliticoData.rpt", 1)
    ElseIf LblTipo.Caption = "CC" Then
        FrmVisRelatorios.Caption = "Relatório de Saída de Materiais - Analítico por Centro de Custo"
        Set XGR_APLICACAO = New CRAXDRT.Application
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidAnaliticoCC.rpt", 1)
    ElseIf LblTipo.Caption = "SP" Then
        FrmVisRelatorios.Caption = "Relatório de Saída de Materiais - Resumo por Período"
        Set XGR_APLICACAO = New CRAXDRT.Application
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidResumoData.rpt", 1)
    ElseIf LblTipo.Caption = "SCC" Then
        FrmVisRelatorios.Caption = "Relatório de Saída de Materiais - Resumo por Centro de Custo"
        Set XGR_APLICACAO = New CRAXDRT.Application
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidResumoCC.rpt", 1)
    ElseIf LblTipo.Caption = "SCAT" Then
        If LblCAT.Caption = "S" Then
            FrmVisRelatorios.Caption = "Relação de Saída de Materiais - Resumo Por Categoria"
            Set XGR_APLICACAO = New CRAXDRT.Application
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidResumoCat.rpt")
        ElseIf LblCAT.Caption = "A" Then
            FrmVisRelatorios.Caption = "Relação de Saída de Materiais - Analítico Por Categoria"
            Set XGR_APLICACAO = New CRAXDRT.Application
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelSaidAnaliticoCat.rpt")
        End If
    End If
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1
    
    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)
    
    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)

    'Natureza
    If LblTipo = "SP" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("NatMaterial").Text = Chr(34) & XLT_TEXTONATMATE & Chr(34)
    ElseIf LblTipo = "SCC" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Natureza").Text = Chr(34) & "Natureza da Operação:" & XLT_TEXTONATUREZ & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Naturezas").Text = Chr(34) & "Natureza da Operação:" & XLT_TEXTONATUREZ & Chr(34)
    End If

    'Almoxarifado
    If FunNulo(XLT_TEXTOALMOXAR) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)
    End If
    
    'Categoria
    XGR_RELATORIO.FormulaFields.GetItemByName("Categoria").Text = Chr(34) & XLT_TEXTOCATEGOR & Chr(34)

    'Matertial
    If LblTipo.Caption <> "SCAT" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Material").Text = Chr(34) & XLT_TEXTOMATERIA & Chr(34)
    End If
    
    'Natureza do Material
    XGR_RELATORIO.FormulaFields.GetItemByName("NatMaterial").Text = Chr(34) & XLT_TEXTONATMATE & Chr(34)

    'nome do material
    If LblTipo.Caption <> "SCAT" Then
        If OptBasico.Value = True Then
            XGR_RELATORIO.FormulaFields.GetItemByName("MaterialTipoNome").Text = Chr(34) & "B" & Chr(34)
        Else
            XGR_RELATORIO.FormulaFields.GetItemByName("MaterialTipoNome").Text = Chr(34) & "G" & Chr(34)
        End If
    End If
    
    'Fornecedor/C.C.Destino
    XGR_RELATORIO.FormulaFields.GetItemByName("FornCrDestino").Text = Chr(34) & XLT_TEXTOFORCRDE & Chr(34)
    If LblTipo.Caption = "P" Or LblTipo.Caption = "SCAT" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("FornCrDestinoTipo").Text = Chr(34) & XLT_TIPOFORNCRDE & Chr(34)
    End If
    
    'Valor Indexado
    If CboIndexador.Text <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & CboIndexador.Text & Chr(34)
    Else
        If Not (LblTipo.Caption = "SCAT" And LblCAT.Caption = "A") Then
            XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
            XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
        End If
    End If

    'subtotal
    If LblTipo.Caption <> "SCAT" Then
        If OptSubTotalSim.Value = True Then
            XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "S" & Chr(34)
        Else
            XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "N" & Chr(34)
        End If
    End If
    
    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    If LblTipo.Caption = "SCAT" And LblCAT.Caption = "S" Then
        FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYSAI, "ConsESTRelSaidResumo"
    End If
    
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub
Private Sub CmdLimpaCrDestino_Click()
    CboCrDestino.BoundText = ""
End Sub
Private Sub CmdLimpaFornecedor_Click()
    CboFornecedor.BoundText = ""
End Sub
Private Sub cmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub

Private Sub cmdLimpaNivel_Click()
    CboNivel.BoundText = ""
End Sub

Private Sub CmdLimparIndexador_Click()
    CboIndexador.Text = ""
    CboIndexador.BoundText = ""
End Sub

Private Sub CmdLimpCategoria_Click()
    CboCategoria.BoundText = ""
End Sub
Private Sub CmdTodasNaturezas_Click()
    
    If (ChkTransferencia.Value = 1) And ChkDevFornecedor.Value = 1 And _
    ChkInventario.Value = 1 And ChkAplSimples.Value = 1 Then
      ChkInventario.Value = 0
      ChkAplSimples.Value = 0
      ChkDevFornecedor.Value = 0
      ChkTransferencia.Value = 0
    End If
    
    If ChkTransferencia.Enabled Then
        ChkTransferencia.Value = 1
    End If
    If ChkDevFornecedor.Enabled Then
        ChkDevFornecedor.Value = 1
    End If
    If ChkAplSimples.Enabled Then
        ChkAplSimples.Value = 1
    End If
    If ChkInventario.Enabled Then
        ChkInventario.Value = 1
    End If
    
End Sub
Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    Set Formulario = FrmRelSaidAnaliticoData
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
    If LblTipo.Caption = "SCAT" Then
        LblNivel.Visible = True
        CboNivel.Visible = True
        cmdLimpaNivel.Visible = True
        LblCodMaterial.Visible = False
        MskMaterial.Visible = False
        CboMaterial.Visible = False
        CmdLimpaMaterial.Visible = False
        FraNomeMaterial.Visible = False
        FraApresentaTotal.Visible = False
        If LblCAT = "A" Then
            FraValores.Visible = False
        End If
    End If

End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelSaidAnaliticoData
    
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
              "      F.focl_tx_Tipo = '3'" & _
              " ORDER BY focl_tx_Fantasia"
    subConectarControleDadosNV DatFornecedor, XGT_SQL, Estatico
    CboFornecedor.BoundText = ""
    
    'carrega CrDestino
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico
    CboCrDestino.BoundText = ""
    MskCrDestino.Mask = ""
    MskCrDestino.Text = ""
    MskCrDestino.Mask = pPCRmascara
    
    'Carrega Indedxadores
    XGT_SQL = "SELECT * FROM Moedas ORDER BY moed_Tx_Descricao"
    subConectarControleDadosNV DatIndexador, XGT_SQL, Estatico
    
    'Carrega Niveis
    XGT_SQL = "SELECT DISTINCT cate_cd_UltNivel FROM Categorias ORDER BY cate_cd_UltNivel"
    subConectarControleDadosNV DatNivel, XGT_SQL, Estatico
    
    'data
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
    'NATUREZA MATERIAL
    ChkComprado.Value = 1
    ChkDoado.Value = 1
    ChkConsignado.Value = 1
    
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
            MsgBox "Não existe Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskCrDestino.PromptInclude = True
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


