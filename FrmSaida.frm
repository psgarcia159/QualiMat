VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSaida 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastramento "
   ClientHeight    =   5370
   ClientLeft      =   4185
   ClientTop       =   1920
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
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
      TabIndex        =   36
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
      TabIndex        =   37
      Top             =   4920
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatCrDestino 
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
      Left            =   6240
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
   Begin Threed.SSPanel PanCadItem 
      Height          =   2460
      Left            =   1230
      TabIndex        =   21
      Top             =   1455
      Visible         =   0   'False
      Width           =   7035
      _Version        =   65536
      _ExtentX        =   12409
      _ExtentY        =   4339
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
         TabIndex        =   35
         Top             =   1920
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
         TabIndex        =   34
         Top             =   1920
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1920
         TabIndex        =   32
         Text            =   "TxtVlQuantidadeItem"
         Top             =   1440
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   22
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
            Bindings        =   "FrmSaida.frx":0000
            Height          =   330
            Left            =   1920
            TabIndex        =   25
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
            TabIndex        =   24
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
            TabIndex        =   26
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaida.frx":001B
            Picture         =   "FrmSaida.frx":046D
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
            TabIndex        =   49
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
            TabIndex        =   48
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
            TabIndex        =   47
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
            TabIndex        =   46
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
            TabIndex        =   45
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
            TabIndex        =   44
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
            TabIndex        =   43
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
            TabIndex        =   42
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
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   38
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
            TabIndex        =   39
            Top             =   585
            Width           =   765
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
            Left            =   120
            TabIndex        =   23
            Top             =   165
            Width           =   765
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmSaida.frx":057F
         Height          =   330
         Left            =   1920
         TabIndex        =   30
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
      Begin VB.Label LblVlUnitIdexado 
         Caption         =   "LblVlUnitIdexado"
         Height          =   255
         Left            =   5280
         TabIndex        =   57
         Top             =   1080
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label LblNovoNormal 
         Caption         =   "LblNovoNormal"
         Height          =   255
         Left            =   5400
         TabIndex        =   56
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblNovoDoacao 
         Caption         =   "LblNovoDoacao"
         Height          =   255
         Left            =   5940
         TabIndex        =   55
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblNovoConsignacao 
         Caption         =   "LblNovoConsignacao"
         Height          =   255
         Left            =   6480
         TabIndex        =   54
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblConsignacao 
         Caption         =   "LblConsignacao"
         Height          =   255
         Left            =   4680
         TabIndex        =   53
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblDoacao 
         Caption         =   "LblDoacao"
         Height          =   255
         Left            =   4140
         TabIndex        =   52
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblNormal 
         Caption         =   "LblNormal"
         Height          =   255
         Left            =   3600
         TabIndex        =   51
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label LblValorUnitario 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValoUnitario"
         Enabled         =   0   'False
         Height          =   315
         Left            =   5280
         TabIndex        =   50
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label LblSaldoTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblSaldoTotal"
         Enabled         =   0   'False
         Height          =   315
         Left            =   1920
         TabIndex        =   28
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label LblSaldo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Saldo do Material:"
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
         Left            =   135
         TabIndex        =   27
         Top             =   765
         Width           =   1725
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
         Height          =   210
         Left            =   135
         TabIndex        =   29
         Top             =   1132
         Width           =   1725
      End
      Begin VB.Label LblVlUnitario 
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
         Left            =   3960
         TabIndex        =   33
         Top             =   1492
         Width           =   1245
      End
      Begin VB.Label LblQuantidade 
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
         Left            =   130
         TabIndex        =   31
         Top             =   1492
         Width           =   1725
      End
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
      Begin VB.TextBox TxtNRequisicao 
         Height          =   315
         Left            =   1800
         MaxLength       =   10
         TabIndex        =   11
         Text            =   "TxtNRequisicao"
         Top             =   1320
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   5040
         TabIndex        =   13
         Top             =   1320
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   24641537
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboCrDestino 
         Bindings        =   "FrmSaida.frx":05A4
         Height          =   315
         Left            =   3120
         TabIndex        =   8
         Top             =   960
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_Estruturado"
         Text            =   "CboCrDestino"
      End
      Begin MSMask.MaskEdBox MskCrDestino 
         Height          =   315
         Left            =   1800
         TabIndex        =   7
         Top             =   960
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimpaCrDestino 
         Height          =   315
         Left            =   8655
         TabIndex        =   9
         Top             =   960
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmSaida.frx":05BF
         Picture         =   "FrmSaida.frx":0A11
      End
      Begin Threed.SSFrame FraItens 
         Height          =   3015
         Left            =   120
         TabIndex        =   16
         Top             =   1680
         Width           =   9015
         _Version        =   65536
         _ExtentX        =   15901
         _ExtentY        =   5318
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
            TabIndex        =   19
            Top             =   600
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
            TabIndex        =   20
            Top             =   960
            Width           =   1245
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
            Left            =   7680
            TabIndex        =   18
            Top             =   240
            Width           =   1245
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   2685
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   7410
            _ExtentX        =   13070
            _ExtentY        =   4736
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
            Columns(2).Caption=   "Un. Forn"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Qtd."
            Columns(3).DataField=   ""
            Columns(3).NumberFormat=   "###,##0.#0"
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Vl Unit."
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "###,##0.#0"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "CodEstoque"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "CodReduzido"
            Columns(6).DataField=   ""
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "Situacao"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodItem"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "CodCategoria"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "QTSNormal"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "QTSDoacao"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "QTSConsignacao"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(13)._VlistStyle=   0
            Columns(13)._MaxComboItems=   5
            Columns(13).Caption=   "SalNormal"
            Columns(13).DataField=   ""
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(14)._VlistStyle=   0
            Columns(14)._MaxComboItems=   5
            Columns(14).Caption=   "SalDoacao"
            Columns(14).DataField=   ""
            Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(15)._VlistStyle=   0
            Columns(15)._MaxComboItems=   5
            Columns(15).Caption=   "SalConsignacao"
            Columns(15).DataField=   ""
            Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(16)._VlistStyle=   0
            Columns(16)._MaxComboItems=   5
            Columns(16).Caption=   "VlUnitIndexado"
            Columns(16).DataField=   ""
            Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   17
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=17"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=5953"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=5874"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049104"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
            Splits(0)._ColumnProps(19)=   "Column(2).Width=900"
            Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=820"
            Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1057297"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=24540316"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=1111"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1032"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1057298"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=1746"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1667"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1057298"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5).AllowSizing=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=1049104"
            Splits(0)._ColumnProps(50)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(51)=   "Column(5).AllowFocus=0"
            Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(53)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(57)=   "Column(6).AllowSizing=0"
            Splits(0)._ColumnProps(58)=   "Column(6)._ColStyle=1049104"
            Splits(0)._ColumnProps(59)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(60)=   "Column(6).AllowFocus=0"
            Splits(0)._ColumnProps(61)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(62)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(63)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(64)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(65)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(66)=   "Column(7).AllowSizing=0"
            Splits(0)._ColumnProps(67)=   "Column(7)._ColStyle=1049104"
            Splits(0)._ColumnProps(68)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(69)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(70)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(71)=   "Column(7)._MinWidth=93240864"
            Splits(0)._ColumnProps(72)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(73)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(74)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(75)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(76)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(77)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(78)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(79)=   "Column(8).AllowFocus=0"
            Splits(0)._ColumnProps(80)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(81)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(82)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(83)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(84)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(85)=   "Column(9).AllowSizing=0"
            Splits(0)._ColumnProps(86)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(87)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(88)=   "Column(9).AllowFocus=0"
            Splits(0)._ColumnProps(89)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(90)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(91)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(92)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(93)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(94)=   "Column(10).AllowSizing=0"
            Splits(0)._ColumnProps(95)=   "Column(10)._ColStyle=1049104"
            Splits(0)._ColumnProps(96)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(97)=   "Column(10).AllowFocus=0"
            Splits(0)._ColumnProps(98)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(99)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(100)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(101)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(102)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(103)=   "Column(11).AllowSizing=0"
            Splits(0)._ColumnProps(104)=   "Column(11)._ColStyle=1049104"
            Splits(0)._ColumnProps(105)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(106)=   "Column(11).AllowFocus=0"
            Splits(0)._ColumnProps(107)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(108)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(109)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(110)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(111)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(112)=   "Column(12).AllowSizing=0"
            Splits(0)._ColumnProps(113)=   "Column(12)._ColStyle=1049104"
            Splits(0)._ColumnProps(114)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(115)=   "Column(12).AllowFocus=0"
            Splits(0)._ColumnProps(116)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(117)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(118)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(119)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(120)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(121)=   "Column(13).AllowSizing=0"
            Splits(0)._ColumnProps(122)=   "Column(13)._ColStyle=1049104"
            Splits(0)._ColumnProps(123)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(124)=   "Column(13).AllowFocus=0"
            Splits(0)._ColumnProps(125)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(126)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(127)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(128)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(129)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(130)=   "Column(14).AllowSizing=0"
            Splits(0)._ColumnProps(131)=   "Column(14)._ColStyle=1049104"
            Splits(0)._ColumnProps(132)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(133)=   "Column(14).AllowFocus=0"
            Splits(0)._ColumnProps(134)=   "Column(14).Order=15"
            Splits(0)._ColumnProps(135)=   "Column(15).Width=2725"
            Splits(0)._ColumnProps(136)=   "Column(15).DividerColor=0"
            Splits(0)._ColumnProps(137)=   "Column(15)._WidthInPix=2646"
            Splits(0)._ColumnProps(138)=   "Column(15)._EditAlways=0"
            Splits(0)._ColumnProps(139)=   "Column(15).AllowSizing=0"
            Splits(0)._ColumnProps(140)=   "Column(15)._ColStyle=1049104"
            Splits(0)._ColumnProps(141)=   "Column(15).Visible=0"
            Splits(0)._ColumnProps(142)=   "Column(15).AllowFocus=0"
            Splits(0)._ColumnProps(143)=   "Column(15).Order=16"
            Splits(0)._ColumnProps(144)=   "Column(16).Width=2725"
            Splits(0)._ColumnProps(145)=   "Column(16).DividerColor=0"
            Splits(0)._ColumnProps(146)=   "Column(16)._WidthInPix=2646"
            Splits(0)._ColumnProps(147)=   "Column(16)._EditAlways=0"
            Splits(0)._ColumnProps(148)=   "Column(16).AllowSizing=0"
            Splits(0)._ColumnProps(149)=   "Column(16)._ColStyle=1049104"
            Splits(0)._ColumnProps(150)=   "Column(16).Visible=0"
            Splits(0)._ColumnProps(151)=   "Column(16).AllowFocus=0"
            Splits(0)._ColumnProps(152)=   "Column(16).Order=17"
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
            _StyleDefs(41)  =   "Splits(0).Columns(2).Style:id=86,.parent=43,.alignment=2,.locked=-1"
            _StyleDefs(42)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(3).Style:id=90,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(46)  =   "Splits(0).Columns(3).HeadingStyle:id=87,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(3).FooterStyle:id=88,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(3).EditorStyle:id=89,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(4).Style:id=94,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(50)  =   "Splits(0).Columns(4).HeadingStyle:id=91,.parent=44"
            _StyleDefs(51)  =   "Splits(0).Columns(4).FooterStyle:id=92,.parent=45"
            _StyleDefs(52)  =   "Splits(0).Columns(4).EditorStyle:id=93,.parent=47"
            _StyleDefs(53)  =   "Splits(0).Columns(5).Style:id=74,.parent=43,.wraptext=0"
            _StyleDefs(54)  =   "Splits(0).Columns(5).HeadingStyle:id=71,.parent=44"
            _StyleDefs(55)  =   "Splits(0).Columns(5).FooterStyle:id=72,.parent=45"
            _StyleDefs(56)  =   "Splits(0).Columns(5).EditorStyle:id=73,.parent=47"
            _StyleDefs(57)  =   "Splits(0).Columns(6).Style:id=78,.parent=43,.wraptext=0"
            _StyleDefs(58)  =   "Splits(0).Columns(6).HeadingStyle:id=75,.parent=44"
            _StyleDefs(59)  =   "Splits(0).Columns(6).FooterStyle:id=76,.parent=45"
            _StyleDefs(60)  =   "Splits(0).Columns(6).EditorStyle:id=77,.parent=47"
            _StyleDefs(61)  =   "Splits(0).Columns(7).Style:id=16,.parent=43,.wraptext=0"
            _StyleDefs(62)  =   "Splits(0).Columns(7).HeadingStyle:id=13,.parent=44"
            _StyleDefs(63)  =   "Splits(0).Columns(7).FooterStyle:id=14,.parent=45"
            _StyleDefs(64)  =   "Splits(0).Columns(7).EditorStyle:id=15,.parent=47"
            _StyleDefs(65)  =   "Splits(0).Columns(8).Style:id=66,.parent=43,.wraptext=0"
            _StyleDefs(66)  =   "Splits(0).Columns(8).HeadingStyle:id=63,.parent=44"
            _StyleDefs(67)  =   "Splits(0).Columns(8).FooterStyle:id=64,.parent=45"
            _StyleDefs(68)  =   "Splits(0).Columns(8).EditorStyle:id=65,.parent=47"
            _StyleDefs(69)  =   "Splits(0).Columns(9).Style:id=70,.parent=43,.wraptext=0"
            _StyleDefs(70)  =   "Splits(0).Columns(9).HeadingStyle:id=67,.parent=44"
            _StyleDefs(71)  =   "Splits(0).Columns(9).FooterStyle:id=68,.parent=45"
            _StyleDefs(72)  =   "Splits(0).Columns(9).EditorStyle:id=69,.parent=47"
            _StyleDefs(73)  =   "Splits(0).Columns(10).Style:id=102,.parent=43,.wraptext=0"
            _StyleDefs(74)  =   "Splits(0).Columns(10).HeadingStyle:id=99,.parent=44"
            _StyleDefs(75)  =   "Splits(0).Columns(10).FooterStyle:id=100,.parent=45"
            _StyleDefs(76)  =   "Splits(0).Columns(10).EditorStyle:id=101,.parent=47"
            _StyleDefs(77)  =   "Splits(0).Columns(11).Style:id=106,.parent=43,.wraptext=0"
            _StyleDefs(78)  =   "Splits(0).Columns(11).HeadingStyle:id=103,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(11).FooterStyle:id=104,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(11).EditorStyle:id=105,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(12).Style:id=110,.parent=43,.wraptext=0"
            _StyleDefs(82)  =   "Splits(0).Columns(12).HeadingStyle:id=107,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(12).FooterStyle:id=108,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(12).EditorStyle:id=109,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(13).Style:id=62,.parent=43,.wraptext=0"
            _StyleDefs(86)  =   "Splits(0).Columns(13).HeadingStyle:id=59,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(13).FooterStyle:id=60,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(13).EditorStyle:id=61,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(14).Style:id=82,.parent=43,.wraptext=0"
            _StyleDefs(90)  =   "Splits(0).Columns(14).HeadingStyle:id=79,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(14).FooterStyle:id=80,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(14).EditorStyle:id=81,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(15).Style:id=98,.parent=43,.wraptext=0"
            _StyleDefs(94)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=47"
            _StyleDefs(97)  =   "Splits(0).Columns(16).Style:id=28,.parent=43,.wraptext=0"
            _StyleDefs(98)  =   "Splits(0).Columns(16).HeadingStyle:id=25,.parent=44"
            _StyleDefs(99)  =   "Splits(0).Columns(16).FooterStyle:id=26,.parent=45"
            _StyleDefs(100) =   "Splits(0).Columns(16).EditorStyle:id=27,.parent=47"
            _StyleDefs(101) =   "Named:id=33:Normal"
            _StyleDefs(102) =   ":id=33,.parent=0"
            _StyleDefs(103) =   "Named:id=34:Heading"
            _StyleDefs(104) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(105) =   ":id=34,.wraptext=-1"
            _StyleDefs(106) =   "Named:id=35:Footing"
            _StyleDefs(107) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(108) =   "Named:id=36:Selected"
            _StyleDefs(109) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(110) =   "Named:id=37:Caption"
            _StyleDefs(111) =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(112) =   "Named:id=38:HighlightRow"
            _StyleDefs(113) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(114) =   "Named:id=39:EvenRow"
            _StyleDefs(115) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(116) =   "Named:id=40:OddRow"
            _StyleDefs(117) =   ":id=40,.parent=33"
            _StyleDefs(118) =   "Named:id=41:RecordSelector"
            _StyleDefs(119) =   ":id=41,.parent=34"
            _StyleDefs(120) =   "Named:id=42:FilterBar"
            _StyleDefs(121) =   ":id=42,.parent=33"
         End
      End
      Begin VB.Label LblDesCrOrigem 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblDesCrOrigem"
         Height          =   315
         Left            =   3120
         TabIndex        =   5
         Top             =   600
         Width           =   5505
      End
      Begin VB.Label LblCodCrOrigem 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblCodCrOrigem"
         Height          =   315
         Left            =   1800
         TabIndex        =   4
         Top             =   600
         Width           =   1200
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         Height          =   315
         Left            =   7845
         TabIndex        =   15
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblVlTotal 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   6480
         TabIndex        =   14
         Top             =   1350
         Width           =   1215
      End
      Begin VB.Label LblDtSaida 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         Caption         =   "Data"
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
         Left            =   3120
         TabIndex        =   12
         Top             =   1350
         Width           =   1815
      End
      Begin VB.Label LblRequisicao 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   165
         TabIndex        =   10
         Top             =   1350
         Width           =   1575
      End
      Begin VB.Label LblCrDestino 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         Caption         =   "C.C. Destino:"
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
         Left            =   165
         TabIndex        =   6
         Top             =   990
         Width           =   1575
      End
      Begin VB.Label LblCrOrigem 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   165
         TabIndex        =   3
         Top             =   630
         Width           =   1575
      End
      Begin VB.Label LblNDocumento 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   165
         TabIndex        =   1
         Top             =   270
         Width           =   1575
      End
      Begin VB.Label LblNumDoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblNumDoc"
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Top             =   240
         Width           =   1200
      End
   End
End
Attribute VB_Name = "FrmSaida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Dim XFL_CODSAIDA            As Long         'ARMAZENA A CHAVE
Dim VFX_ITENS               As New XArray   'ARMAZENA OS ITENS DA DEVOLUCAO
Dim XFT_ITENSMATERIAIS      As String       'ARMAZENA TIPO DE MOVIMENTO - I- INCLUSÃO, A- ALTERACAO
Dim XFD_ULTIMASAIDA         As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFF_SLNORMATUAL         As Double
Dim XFF_SLDOAMATUAL         As Double
Dim XFF_SLCONMATUAL         As Double
Private Sub CboCrDestino_Change()
    If CboCrDestino.Text <> "" Then
        DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
        MskCrDestino.Mask = ""
        MskCrDestino.Text = DatCrDestino.Recordset.Fields("cere_cd_estruturado").Value
        MskCrDestino.Mask = pPCRmascara
    Else
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
    End If
End Sub
Private Sub CboMaterial_Change()
    Dim XLO_CUSTOMEDIO  As Object
    Dim XLO_CATEGORIA   As Object
    If CboMaterial.Text <> "" Then
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
                
        'CUSTOM MEDIO
        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & XFT_CODALMOXARIFADO & _
                  "' AND mate_cd_reduzido=" & DatMateriais.Recordset.Fields("mate_cd_reduzido")
        subQOpenRecordset XLO_CUSTOMEDIO, XGT_SQL, Estatico
        If Not XLO_CUSTOMEDIO.EOF Then
            If CDbl(Trim(LblNovoNormal.Caption)) = 0 And CDbl(Trim(LblNovoDoacao.Caption)) = 0 And CDbl(Trim(LblNovoConsignacao.Caption)) = 0 Then
                LblSaldoTotal.Caption = XLO_CUSTOMEDIO.Fields("slma_vl_SaldoNormal") + _
                                        XLO_CUSTOMEDIO.Fields("slma_vl_SaldoDoacao") + _
                                        XLO_CUSTOMEDIO.Fields("slma_vl_SaldoConsignacao")
                LblSaldoTotal.Caption = FunFormtCasaDesc(LblSaldoTotal.Caption, 0)
                LblNormal.Caption = XLO_CUSTOMEDIO.Fields("slma_vl_SaldoNormal")
                LblDoacao.Caption = XLO_CUSTOMEDIO.Fields("slma_vl_SaldoDoacao")
                LblConsignacao.Caption = XLO_CUSTOMEDIO.Fields("slma_vl_SaldoConsignacao")
            End If
            LblNovoNormal.Caption = 0
            LblNovoDoacao.Caption = 0
            LblNovoConsignacao.Caption = 0
            LblValorUnitario.Caption = FunFormtCasaDesc(FunNuloVal(XLO_CUSTOMEDIO.Fields("slma_vl_CustoMedioNacional")), 0)
            LblVlUnitIdexado.Caption = XLO_CUSTOMEDIO.Fields("slma_vl_CustoMedioIndexado")
        End If
        XLO_CUSTOMEDIO.Close
        
        'unidades de Fornecimento
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDados DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
        
        'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        subQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLO_CATEGORIA.Fields("cate_cd_UltNivel")
        XLO_CATEGORIA.Close
    Else
        SubAjustaPainelCategoria "", pCategoriaNivel
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        CboUnidadeFornecimento.BoundText = ""
        LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
        LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
        TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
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
                             CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblSaldoTotal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblSaldoTotal.Caption), _
                                         CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNormal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                    FunNuloVal(LblNormal.Caption), _
                                    CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblDoacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                    FunNuloVal(LblDoacao.Caption), _
                                    CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblConsignacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                         FunNuloVal(LblConsignacao.Caption), _
                                         CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoNormal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblNovoNormal.Caption), _
                                        CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoDoacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblNovoDoacao.Caption), _
                                        CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoConsignacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                             FunNuloVal(LblNovoConsignacao.Caption), _
                                             CboUnidadeFornecimento.Text, XFT_UNIITEM)
                TxtVlQuantidade.Text = CDbl(XLF_QTNOVA)
                TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
                XLF_FATOR = XLF_QTATUAL / XLF_QTNOVA
            Else
                If FunNulo(XFT_UNIITEM) = "" Then
                    XFT_UNIITEM = CboUnidadeFornecimento.Text
                End If
                XLF_QTNOVA = FunConverteUnContr(CboMaterial.BoundText, _
                            "1", CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblSaldoTotal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblSaldoTotal.Caption), _
                                         CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNormal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                    FunNuloVal(LblNormal.Caption), _
                                    CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblDoacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                    FunNuloVal(LblDoacao.Caption), _
                                    CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblConsignacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                         FunNuloVal(LblConsignacao.Caption), _
                                         CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoNormal.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblNovoNormal.Caption), _
                                        CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoDoacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                        FunNuloVal(LblNovoDoacao.Caption), _
                                        CboUnidadeFornecimento.Text, XFT_UNIITEM)
                LblNovoConsignacao.Caption = FunConverteUnContr(CboMaterial.BoundText, _
                                             FunNuloVal(LblNovoConsignacao.Caption), _
                                             CboUnidadeFornecimento.Text, XFT_UNIITEM)
                XLF_FATOR = 1 / XLF_QTNOVA
            End If
            LblVlUnitIdexado.Caption = CDbl(LblVlUnitIdexado.Caption) * XLF_FATOR
            LblValorUnitario.Caption = CDbl(LblValorUnitario.Caption) * XLF_FATOR
            LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)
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
        LblSaldoTotal.Caption = 0
        LblNormal.Caption = 0
        LblDoacao.Caption = 0
        LblConsignacao.Caption = 0
        LblNovoNormal.Caption = 0
        LblNovoDoacao.Caption = 0
        LblNovoConsignacao.Caption = 0
        LblVlUnitIdexado.Caption = 0
        LblValorUnitario.Caption = 0
        TxtVlQuantidade.Text = 0
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido =" & _
                  TDBGrid1.Columns("CodReduzido").Value & " ORDER BY mate_tx_NomeGenerico"
        subConectarControleDados DatMateriais, XGT_SQL, Estatico
        CboMaterial.Text = ""
        XFT_UNIITEM = ""
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
        CboMaterial.Enabled = False
        mskCodMaterial.Enabled = False
        LblCodMaterial.Enabled = False
        CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
        For XGI_INDICE = 0 To LblCategoria.UBound - 1
            LblCategoria(XGI_INDICE).Enabled = False
        Next
        LblValorUnitario.Caption = CDbl(TDBGrid1.Columns("Vl Unit.").Value)
        LblVlUnitIdexado.Caption = CDbl(TDBGrid1.Columns("VlUnitIndexado"))
        TxtVlQuantidade.Text = CDbl(TDBGrid1.Columns("Qtd.").Value)
        If CDbl(Trim(TDBGrid1.Columns("SalNormal"))) <> 0 Then
            LblNormal.Caption = CDbl(Trim(TDBGrid1.Columns("SalNormal"))) + CDbl(FunNuloVal(TDBGrid1.Columns("QTSNormal")))
        Else
            LblNormal.Caption = CDbl(Trim(LblNormal.Caption)) + CDbl(FunNuloVal(TDBGrid1.Columns("QTSNormal")))
        End If
        If CDbl(Trim(TDBGrid1.Columns("SalDoacao"))) <> 0 Then
            LblDoacao.Caption = CDbl(Trim(TDBGrid1.Columns("SalDoacao"))) + CDbl(FunNuloVal(TDBGrid1.Columns("qtsDoacao")))
        Else
            LblDoacao.Caption = CDbl(Trim(LblDoacao.Caption)) + CDbl(FunNuloVal(TDBGrid1.Columns("qtsDoacao")))
        End If
        If CDbl(Trim(TDBGrid1.Columns("SalConsignacao"))) <> 0 Then
            LblConsignacao.Caption = CDbl(Trim(TDBGrid1.Columns("SalConsignacao"))) + CDbl(FunNuloVal(TDBGrid1.Columns("QTSConsignacao")))
        Else
            LblConsignacao.Caption = CDbl(Trim(LblConsignacao.Caption)) + CDbl(FunNuloVal(TDBGrid1.Columns("QTSConsignacao")))
        End If
        LblNovoNormal.Caption = CDbl(FunNuloVal(TDBGrid1.Columns("qtsNormal")))
        LblNovoDoacao.Caption = CDbl(FunNuloVal(TDBGrid1.Columns("qtsDoacao")))
        LblNovoConsignacao.Caption = CDbl(FunNuloVal(TDBGrid1.Columns("qtsConsignacao")))
        LblSaldoTotal.Caption = CDbl(Trim(LblNormal.Caption)) + _
                                CDbl(Trim(LblDoacao.Caption)) + _
                                CDbl(Trim(LblConsignacao.Caption))
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdRetornar.Enabled = False
        TxtVlQuantidade.SetFocus
    End If
End Sub
Private Sub CmdConfirmarItem_Click()
    Dim XLT_NATUREZA As String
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
    If XInserir = "I" Then
        If CDbl(TxtVlQuantidade.Text) > CDbl(Trim(LblSaldoTotal.Caption)) Then
            MsgBox "A Quantidade não pode ser Superior ao Saldo do Material", vbCritical, "ATENÇÃO"
            TxtVlQuantidade.SetFocus
            Exit Sub
        End If
    Else
        If CDbl(TxtVlQuantidade.Text) > (CDbl(Trim(LblNormal.Caption)) + CDbl(Trim(LblDoacao.Caption)) + CDbl(Trim(LblConsignacao.Caption))) Then
            MsgBox "A Quantidade não pode ser Superior ao Saldo do Material", vbCritical, "ATENÇÃO"
            TxtVlQuantidade.SetFocus
            Exit Sub
        End If
    End If
    'VALOR UNITARIO
    If CDbl(Trim(LblValorUnitario.Caption)) = 0 Then
        MsgBox "Este Material não pode ser utilizado,  pois não possui Valor de Custo Médio", _
               vbInformation + vbOKOnly, , "ATENÇÃO"
        Exit Sub
    End If
    'verifica se item ja cadastrado
    If XFT_ITENSMATERIAIS = "I" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 6) = FunNulo(DatMateriais.Recordset!mate_cd_Reduzido) Then
                If VFX_ITENS(XGI_INDICE, 8) <> "E" Then
                    MsgBox "Item Já Cadastrado", vbCritical + vbOKOnly, "ATENÇÃO"
                Else
                    MsgBox "Item já Cadastrado e Marcado para Exclusão", vbCritical, "ATENÇÃO"
                End If
                Exit Sub
            End If
        Next
    End If
    'SELECIONA A NATUREZA
    'grava
    If XFT_ITENSMATERIAIS = "I" Then
        subInsereRegistroVetor Array( _
            Format(DatMateriais.Recordset!mate_cd_Reduzido, "00000") & "-" & DatMateriais.Recordset!mate_nr_Digito, _
            FunNulo(DatMateriais.Recordset!mate_tx_NomeGenerico), _
            CboUnidadeFornecimento.BoundText, _
            TxtVlQuantidade.Text, _
            LblValorUnitario.Caption, _
            FunNulo(DatMateriais.Recordset!mate_cd_Estoque), _
            FunNulo(DatMateriais.Recordset!mate_cd_Reduzido), _
            XFT_ITENSMATERIAIS, _
            0, _
            FunNulo(DatMateriais.Recordset.Fields("cate_cd_Categoria")), _
            FunNuloVal(LblNovoNormal.Caption), _
            FunNuloVal(LblNovoDoacao.Caption), _
            FunNuloVal(LblNovoConsignacao.Caption), _
            FunNuloVal(CDbl(Trim(LblNormal.Caption)) - CDbl(Trim(LblNovoNormal.Caption))), _
            FunNuloVal(CDbl(Trim(LblDoacao.Caption)) - CDbl(Trim(LblNovoDoacao.Caption))), _
            FunNuloVal(CDbl(Trim(LblConsignacao.Caption)) - CDbl(Trim(LblNovoConsignacao.Caption))), _
            FunNuloVal(CDbl(Trim(LblVlUnitIdexado.Caption)))), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        VFX_ITENS(TDBGrid1.row, 2) = CboUnidadeFornecimento.BoundText
        VFX_ITENS(TDBGrid1.row, 3) = CDbl(TxtVlQuantidade.Text)
        VFX_ITENS(TDBGrid1.row, 4) = CDbl(LblValorUnitario.Caption)
        VFX_ITENS(TDBGrid1.row, 10) = CDbl(Trim(LblNovoNormal.Caption))
        VFX_ITENS(TDBGrid1.row, 11) = CDbl(Trim(LblNovoDoacao.Caption))
        VFX_ITENS(TDBGrid1.row, 12) = CDbl(Trim(LblNovoConsignacao.Caption))
        VFX_ITENS(TDBGrid1.row, 13) = CDbl(Trim(LblNormal.Caption)) - CDbl(Trim(LblNovoNormal.Caption))
        VFX_ITENS(TDBGrid1.row, 14) = CDbl(Trim(LblDoacao.Caption)) - CDbl(Trim(LblNovoDoacao.Caption))
        VFX_ITENS(TDBGrid1.row, 15) = CDbl(Trim(LblConsignacao.Caption)) - CDbl(Trim(LblNovoConsignacao.Caption))
        VFX_ITENS(TDBGrid1.row, 16) = CDbl(Trim(LblVlUnitIdexado.Caption))
        VFX_ITENS(TDBGrid1.row, 7) = XFT_ITENSMATERIAIS
        TDBGrid1.Update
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
                       VFX_ITENS(XGI_INDICE, 7) <> "E" Then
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
    
    Dim XLT_LISTAMAT As String
    
    XFT_ITENSMATERIAIS = "I"
    XFT_UNIITEM = ""
    SubAjustaPainelCategoria "", pCategoriaNivel
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
    TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
    LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XLT_LISTAMAT = XLT_LISTAMAT & VFX_ITENS(XGI_INDICE, 6)
        If XGI_INDICE < VFX_ITENS.UpperBound(1) Then
            XLT_LISTAMAT = XLT_LISTAMAT & ","
        End If
    Next
    'MATERIAIS - combo
    If FunNulo(XLT_LISTAMAT) = "" Then
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
    Else
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido not in (" & _
                  XLT_LISTAMAT & ") ORDER BY mate_tx_NomeGenerico"
    End If
    subConectarControleDados DatMateriais, XGT_SQL, Estatico

    CboMaterial.BoundText = ""
    CboMaterial.Enabled = True
    mskCodMaterial.Enabled = True
    LblCodMaterial.Enabled = True
    For XGI_INDICE = 0 To LblCategoria.UBound - 1
        LblCategoria(XGI_INDICE).Enabled = True
    Next
    LblNormal.Caption = 0
    LblDoacao.Caption = 0
    LblConsignacao.Caption = 0
    LblNovoNormal.Caption = 0
    LblNovoDoacao.Caption = 0
    LblNovoConsignacao.Caption = 0
    LblVlUnitIdexado.Caption = 0
    CboUnidadeFornecimento.BoundText = ""
    fraDevolucao.Enabled = False
    CmdGravar.Enabled = False
    CmdRetornar.Enabled = False
    mskCodMaterial.SetFocus
End Sub
Private Sub cmdLimpaCrDestino_Click()
    CboCrDestino.BoundText = ""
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
    Dim XLO_SAIDA As Object
    
    Set Formulario = FrmSaida
    
    'seleciona dados do almoxarifado
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    subQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    LblCodCrOrigem.Caption = XLO_SAIDA.Fields("cere_cd_Estruturado").Value
    LblCodCrOrigem.Enabled = False
    LblDesCrOrigem.Caption = XLO_SAIDA.Fields("cere_tx_Descricao")
    LblDesCrOrigem.Enabled = False
    XLO_SAIDA.Close
    
    'seleciona os outros CR
    XGT_SQL = "SELECT * FROM CentroResultados WHERE " & _
              "empr_cd_empresa=" & PCodEmpresa
    If XGT_ESTOQUESAIDA <> 4 Then
        XGT_SQL = XGT_SQL & " AND cere_cd_Pcr<>'" & XFT_CODALMOXARIFADO & "' ORDER BY cere_tx_Descricao"
    Else
        XGT_SQL = XGT_SQL & " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    End If
    subConectarControleDados DatCrDestino, XGT_SQL, Estatico
    
    Select Case XGT_ESTOQUESAIDA
        Case "1"    'TRANSFERENCIA
            FrmSaida.Caption = "Cadastramento de Transferência"
            LblDtSaida.Caption = LblDtSaida.Caption & " da Transferência:"
        Case "3"    'DEVOLUÇÃO DE CC
            FrmSaida.Caption = "Cadastramento de Centro de Custo"
            LblDtSaida.Caption = LblDtSaida.Caption & " da Devolução:"
        Case "4"    'APLICACAO
            FrmSaida.Caption = "Cadastramento de Aplicação"
            LblDtSaida.Caption = LblDtSaida.Caption & " da Aplicação:"
            CboCrDestino.BoundText = DatCrDestino.Recordset.Fields("cere_cd_Estruturado")
            MskCrDestino.Enabled = False
            CboCrDestino.Enabled = False
            CmdLimpaCrDestino.Enabled = False
    End Select
    
    'PREPARA PAINEL INFORMATIVO DO MATERIAL
    'Valores padrão
    PanCadItem.Height = 2460
    PanCadItem.Top = 1455
    PanCategoria.Height = 540
    LblSaldo.Top = 772
    LblNormal.Top = 772
    LblDoacao.Top = 772
    LblConsignacao.Top = 772
    LblNovoNormal.Top = 772
    LblNovoDoacao.Top = 772
    LblNovoConsignacao.Top = 772
    LblSaldoTotal.Top = 720
    LblUnidade.Top = 1125
    LblVlUnitIdexado.Top = 1125
    CboUnidadeFornecimento.Top = 1080
    LblQuantidade.Top = 1492
    TxtVlQuantidade.Top = 1440
    LblVlUnitario.Top = 1492
    LblValorUnitario.Top = 1440
    CmdConfirmarItem.Top = 1920
    CmdSairItem.Top = 1920
    PanCadItem.Height = PanCadItem.Height + (pCategoriaNivel * 300)
    PanCadItem.Top = PanCadItem.Top - (pCategoriaNivel * 150)
    PanCategoria.Height = PanCategoria.Height + (pCategoriaNivel * 300)
    LblSaldo.Top = LblSaldo.Top + (pCategoriaNivel * 300)
    LblNormal.Top = LblNormal.Top + (pCategoriaNivel * 300)
    LblDoacao.Top = LblDoacao.Top + (pCategoriaNivel * 300)
    LblConsignacao.Top = LblConsignacao.Top + (pCategoriaNivel * 300)
    LblNovoNormal.Top = LblNovoNormal.Top + (pCategoriaNivel * 300)
    LblNovoDoacao.Top = LblNovoDoacao.Top + (pCategoriaNivel * 300)
    LblNovoConsignacao.Top = LblNovoConsignacao.Top + (pCategoriaNivel * 300)
    LblSaldoTotal.Top = LblSaldoTotal.Top + (pCategoriaNivel * 300)
    LblUnidade.Top = LblUnidade.Top + (pCategoriaNivel * 300)
    LblVlUnitIdexado.Top = LblVlUnitIdexado.Top + (pCategoriaNivel * 300)
    CboUnidadeFornecimento.Top = CboUnidadeFornecimento.Top + (pCategoriaNivel * 300)
    LblQuantidade.Top = LblQuantidade.Top + (pCategoriaNivel * 300)
    TxtVlQuantidade.Top = TxtVlQuantidade.Top + (pCategoriaNivel * 300)
    LblVlUnitario.Top = LblVlUnitario.Top + (pCategoriaNivel * 300)
    LblValorUnitario.Top = LblValorUnitario.Top + (pCategoriaNivel * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
    CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)
    
    'PEGA ULTIMA ENTRADA
    XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
              XFT_CODALMOXARIFADO & "' ORDER BY enma_dt_Entrada DESC"
    subQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        XFD_ULTIMASAIDA = XLO_SAIDA.Fields("enma_dt_Entrada")
    Else
        XFD_ULTIMASAIDA = Date
    End If
    XLO_SAIDA.Close
    
    If XInserir = "I" Then
        XFL_CODSAIDA = Chave
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        XFL_CODSAIDA = Chave
        subPreencheCampos
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    LblNumDoc.Caption = ""
    If XGT_ESTOQUESAIDA <> "4" Then
        CboCrDestino.BoundText = ""
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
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
    Dim XLL_CODMATATUAL As Long
    
    'OBJETOS
    Dim XLO_SAIDA   As Object
    Dim XLO_ITENS   As Object
    
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    
    XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem =" & Chave
    subQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        LblNumDoc.Caption = XLO_SAIDA.Fields("sama_nr_NotaFiscal")
        DatCrDestino.Recordset.MoveFirst
        DatCrDestino.Recordset.Find "cere_cd_pcr = '" & XLO_SAIDA.Fields("cere_cd_PcrDestino") & "'"
        CboCrDestino.BoundText = DatCrDestino.Recordset.Fields("cere_cd_estruturado").Value
        TxtNRequisicao.Text = FunNulo(XLO_SAIDA.Fields("sama_nr_Requisicao"))
        DtpDTMovimento.Value = FunNulo(XLO_SAIDA.Fields("sama_dt_Saida"))
        LblValorTotal.Caption = FunNuloVal(XLO_SAIDA.Fields("sama_vl_TotalSaida"))
        
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & Chave & _
                  " ORDER BY sama_nr_Ordem, mate_cd_Reduzido, itsa_cd_Codigo"
        subQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        If XLO_ITENS.RecordCount > 0 Then
            XLO_ITENS.MoveFirst
            Do While Not XLO_ITENS.EOF
                If XLL_CODMATATUAL <> XLO_ITENS.Fields("mate_cd_reduzido").Value Then
                    XLT_CODMATERIAL = Format(XLO_ITENS.Fields("mate_cd_reduzido").Value, "00000") & "-" _
                                           & XLO_ITENS.Fields("mate_nr_Digito").Value
                    If VFX_ITENS(0, 0) = Empty Then
                        XGI_INDICE = 0
                    Else
                        VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                        XGI_INDICE = VFX_ITENS.UpperBound(1)
                    End If
                    XLL_CODMATATUAL = XLO_ITENS.Fields("mate_cd_reduzido").Value
                End If
                VFX_ITENS(XGI_INDICE, 0) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS.Fields("mate_tx_NomeGenerico").Value)
                VFX_ITENS(XGI_INDICE, 2) = FunNulo(XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value)
                VFX_ITENS(XGI_INDICE, 3) = CDbl(VFX_ITENS(XGI_INDICE, 3)) + CDbl(FunNuloVal(XLO_ITENS.Fields("itsa_vl_QuantSaida").Value))
                VFX_ITENS(XGI_INDICE, 4) = FunNuloVal(XLO_ITENS.Fields("itsa_vl_Unitario").Value)
                VFX_ITENS(XGI_INDICE, 5) = FunNulo(XLO_ITENS.Fields("mate_cd_Estoque").Value)
                VFX_ITENS(XGI_INDICE, 6) = FunNulo(XLO_ITENS.Fields("mate_cd_reduzido").Value)
                VFX_ITENS(XGI_INDICE, 7) = ""
                VFX_ITENS(XGI_INDICE, 8) = FunNuloVal(XLO_ITENS.Fields("itsa_cd_Codigo").Value)
                VFX_ITENS(XGI_INDICE, 9) = FunNuloVal(XLO_ITENS.Fields("cate_cd_categoria").Value)
                Select Case FunNulo(XLO_ITENS.Fields("itsa_cd_NaturezaItem").Value)
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 10) = FunNuloVal(XLO_ITENS.Fields("itsa_vl_QuantSaida").Value)
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 11) = FunNuloVal(XLO_ITENS.Fields("itsa_vl_QuantSaida").Value)
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 12) = FunNuloVal(XLO_ITENS.Fields("itsa_vl_QuantSaida").Value)
                End Select
                VFX_ITENS(XGI_INDICE, 13) = 0
                VFX_ITENS(XGI_INDICE, 14) = 0
                VFX_ITENS(XGI_INDICE, 15) = 0
                'PEGA SALDO MATERIAL
                VFX_ITENS(XGI_INDICE, 16) = FunNuloVal(XLO_ITENS.Fields("itsa_vl_CustoIndexador").Value)
                XLO_ITENS.MoveNext
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
    End If
    Screen.MousePointer = vbDefault
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
    On Error GoTo TrataErro

    'VARIAVEIS
    Dim XLL_CODITEM As Long
    Dim XLI_INDNATU As Integer
    Dim XLT_NATITEM As String
    Dim XLI_NATUIND As Integer
    Dim VLX_ITENS   As New XArray

    'OBJETOS
    Dim XLO_SAIDA As Object
    Dim XLO_ITEM As Object

    If funChecarCampos Then Exit Sub
    
    Screen.MousePointer = vbHourglass

    Conexao.BeginTrans

    If XInserir = "I" Then
        'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        subQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA
        subQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
    'DADOS DA NOTA
    XLO_SAIDA.Fields("sama_dt_Saida") = DtpDTMovimento.Value
    XLO_SAIDA.Fields("cere_cd_PcrOrigem") = XFT_CODALMOXARIFADO
    XLO_SAIDA.Fields("cere_cd_PcrDestino") = DatCrDestino.Recordset.Fields("cere_cd_Pcr")
    XLO_SAIDA.Fields("sama_nr_Requisicao") = FunNulo(TxtNRequisicao.Text)
    'VALORES
    XLO_SAIDA.Fields("sama_vl_TotalSaida") = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_SAIDA.Fields("sama_cd_NaturezaDocumento") = XGT_ESTOQUESAIDA
    XLO_SAIDA.Fields("func_cd_operador") = func_cd_operador
    XLO_SAIDA.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODSAIDA = XLO_SAIDA.Fields("sama_nr_Ordem")
        Chave = XLO_SAIDA.Fields(Ordem)
        LblNumDoc.Caption = Format(XFL_CODSAIDA, "0000") & "/" & Format(DtpDTMovimento.Value, "YY")
        XLO_SAIDA.Fields("sama_nr_NotaFiscal") = LblNumDoc.Caption
    End If
    XLO_SAIDA.Update
    XLO_SAIDA.Close
    Conexao.CommitTrans

    'GRAVA ITENS
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
              XFL_CODSAIDA
    subQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    Conexao.BeginTrans
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        For XLI_INDNATU = 0 To 2
            Select Case XLI_INDNATU
                Case 0
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='N'"
                    XLO_ITEM.Filter = XGT_SQL
                    XLT_NATITEM = "N"
                    XLI_NATUIND = 10
                Case 1
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='D'"
                    XLO_ITEM.Filter = XGT_SQL
                    XLT_NATITEM = "D"
                    XLI_NATUIND = 11
                Case 2
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='C'"
                    XLO_ITEM.Filter = XGT_SQL
                    XLT_NATITEM = "C"
                    XLI_NATUIND = 12
            End Select
            If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                If CDbl(VFX_ITENS(XGI_INDICE, XLI_NATUIND)) > 0 Then
                    If XLO_ITEM.RecordCount = 0 Then
                        XLO_ITEM.AddNew
                        XLO_ITEM.Fields("sama_nr_Ordem") = XFL_CODSAIDA
                        XLO_ITEM.Fields("mate_cd_Reduzido") = VFX_ITENS(XGI_INDICE, 6)
                        XLO_ITEM.Fields("itsa_cd_NaturezaItem") = XLT_NATITEM
                    Else
                        XLL_CODITEM = XLO_ITEM.Fields("itsa_cd_Codigo")
                    End If
                    XLO_ITEM.Fields("unfo_cd_UnidadeFornecimento") = VFX_ITENS(XGI_INDICE, 2)
                    XLO_ITEM.Fields("itsa_vl_Unitario") = CDbl(VFX_ITENS(XGI_INDICE, 4))
                    XLO_ITEM.Fields("itsa_vl_QuantSaida") = CDbl(VFX_ITENS(XGI_INDICE, XLI_NATUIND))
                    XLO_ITEM.Fields("itsa_vl_CustoIndexador") = CDbl(VFX_ITENS(XGI_INDICE, 16))
                    XLO_ITEM.Update
                Else
                    If XLO_ITEM.RecordCount <> 0 Then
                        XLO_ITEM.Delete
                        XLO_ITEM.Update
                    End If
                End If
            Else
                If XLO_ITEM.RecordCount <> 0 Then
                    XLO_ITEM.Delete
                    XLO_ITEM.Update
                End If
            End If
        Next
    Next
    Conexao.CommitTrans
    XLO_ITEM.Close

    'ARMAZENA OS ITENS NA ARRAY, CASO SEJA EFETUADO O CALCULO RETROATIVO
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XFL_CODSAIDA
    subQOpenRecordset XLO_ITEM, XGT_SQL, Estatico
    VLX_ITENS.ReDim 0, XLO_ITEM.RecordCount - 1, 0, 14
    XGI_INDICE = -1
    Do While Not XLO_ITEM.EOF
        XGI_INDICE = XGI_INDICE + 1
        XLL_CODITEM = XLO_ITEM.Fields("mate_cd_Reduzido")
        XLT_NATITEM = XLO_ITEM.Fields("itsa_cd_NaturezaItem")
        VLX_ITENS(XGI_INDICE, 9) = XLL_CODITEM
        VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
        XLO_ITEM.MoveNext
    Loop
    XLO_ITEM.Close
    

    'atualiza saldo do material e Custo Medio
    If XInserir = "I" Then
        If DtpDTMovimento.Value = XFD_ULTIMASAIDA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
            SubInclusaoSalCMSaida VFX_ITENS, XFT_CODALMOXARIFADO
        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
            SubSaldoCMTotal VLX_ITENS, XFT_CODALMOXARIFADO
        End If
    Else
        SubSaldoCMTotal VLX_ITENS, XFT_CODALMOXARIFADO
    End If
    Screen.MousePointer = vbDefault
    Unload Formulario

    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmSaida
    If MskCrDestino.Enabled Then
        MskCrDestino.SetFocus
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
    Dim XLO_SALDO As Object
    Dim XLF_SALDO As Double
    funChecarCampos = True
    If FunObrigatorioCBO(CboCrDestino, "O Centro de Custo Destino é Obrigatório") Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 7) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If
    If DtpDTMovimento.Value > Date Then
        MsgBox "A " & Left(LblDtSaida.Caption, Len(LblDtSaida.Caption) - 1) & _
        " Não pode ser Superior a data Corrente", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    'CHECA SALDO DO MATERIAL
    If DtpDTMovimento.Value < Date Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            'VERIFICA DATA DA ULTIMA ENTRADA
            XGT_SQL = "SELECT * FROM ConsESTEntradaSaidas WHERE " & _
                      "CodMaterial=" & VFX_ITENS(XGI_INDICE, 6) & _
                      "AND Movimento<=" & FunNuloData(DtpDTMovimento.Value, NomeSgbd)

            If XInserir <> "I" Then
                XGT_SQL = XGT_SQL & " AND CodOrdem <>" & XFL_CODSAIDA
            End If
            XGT_SQL = XGT_SQL & " ORDER BY Movimento, Situacao"
            subQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
            XLO_SALDO.Filter = "situacao='E'"
            If XLO_SALDO.EOF Then
                MsgBox "O Material abaixo não possui Saldo Disponivel na data solicitada" & _
                Chr(10) & "Código...: " & VFX_ITENS(XGI_INDICE, 0) & _
                Chr(10) & "Descrição: " & VFX_ITENS(XGI_INDICE, 1) & "" _
                , vbCritical, "ATENÇÃO"
                Exit Function
            Else
                XLO_SALDO.Filter = ""
                XLF_SALDO = 0
                XLO_SALDO.MoveFirst
                Do While Not XLO_SALDO.EOF
                    If XLO_SALDO.Fields("Situacao") = "E" Then
                        XLF_SALDO = XLF_SALDO + FunConverteUnContrPadrao(XLO_SALDO.Fields("CodMaterial"), _
                                                                        XLO_SALDO.Fields("UniMaterial"), _
                                                                        XLO_SALDO.Fields("QtItem"))
                    Else
                        XLF_SALDO = XLF_SALDO - FunConverteUnContrPadrao(XLO_SALDO.Fields("CodMaterial"), _
                                                                        XLO_SALDO.Fields("UniMaterial"), _
                                                                        XLO_SALDO.Fields("QtItem"))
                    End If
                    XLO_SALDO.MoveNext
                Loop
                If (XLF_SALDO - FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 6), _
                                                        VFX_ITENS(XGI_INDICE, 2), _
                                                        VFX_ITENS(XGI_INDICE, 3))) < 0 Then
                    MsgBox "O Material abaixo não possui Saldo Disponivel na data solicitada" & _
                    Chr(10) & "Código...: " & VFX_ITENS(XGI_INDICE, 0) & _
                    Chr(10) & "Descrição: " & VFX_ITENS(XGI_INDICE, 1) & "" _
                    , vbCritical, "ATENÇÃO"
                    Exit Function
                End If
            End If
        Next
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
Private Sub MskCrDestino_GotFocus()
    subSelecionaMSK MskCrDestino
End Sub
Private Sub MskCrDestino_LostFocus()
    MskCrDestino.PromptInclude = False
    If Len(Trim(MskCrDestino.Text)) <> 0 Then
        MskCrDestino.Text = Format(MskCrDestino.Text, Replace(pPCRmascara, "9", "0"))
        MskCrDestino.PromptInclude = True
        If MskCrDestino.Text = LblCodCrOrigem.Caption Then
            MsgBox "O almoxarifado Central não Pode ser Utilizado neste Caso", _
            vbCritical + vbOKOnly, "ATENÇÃO"
            MskCrDestino.SetFocus
        Else
            CboCrDestino.BoundText = MskCrDestino.Text
            If CboCrDestino.Text = "" Then
                MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
                MskCrDestino.SetFocus
            End If
        End If
    End If
    MskCrDestino.PromptInclude = True
End Sub
Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub
Private Sub TxtVlQuantidade_GotFocus()
    subSelecionaTXT TxtVlQuantidade
End Sub
Private Sub TxtVlQuantidade_LostFocus()
    Dim XLF_SALDO       As Double
    Dim XLF_SALDOTOTAL  As Double
    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
        TxtVlQuantidade.Text = 0
    Else
        If IsNumeric(TxtVlQuantidade.Text) Then
            TxtVlQuantidade.Text = TxtVlQuantidade.Text
            'distribuição pela natureza
            XLF_SALDOTOTAL = CDbl(Trim(LblNormal.Caption)) + CDbl(Trim(LblDoacao.Caption)) + CDbl(Trim(LblConsignacao.Caption))
            If CDbl(TxtVlQuantidade.Text) <= CDbl(XLF_SALDOTOTAL) Then
                LblNovoNormal.Caption = 0
                LblNovoDoacao.Caption = 0
                LblNovoConsignacao.Caption = 0
                If CDbl(TxtVlQuantidade.Text) <= CDbl(Trim(LblNormal.Caption)) Then
                    LblNovoNormal.Caption = CDbl(TxtVlQuantidade.Text)
                Else
                    LblNovoNormal.Caption = CDbl(Trim(LblNormal.Caption))
                    XLF_SALDO = CDbl(TxtVlQuantidade.Text) - CDbl(Trim(LblNormal.Caption))
                    If XLF_SALDO <= CDbl(Trim(LblDoacao.Caption)) Then
                        LblNovoDoacao.Caption = XLF_SALDO
                    Else
                        LblNovoDoacao.Caption = CDbl(Trim(LblDoacao.Caption))
                        XLF_SALDO = XLF_SALDO - CDbl(Trim(LblDoacao.Caption))
                        LblNovoConsignacao.Caption = XLF_SALDO
                    End If
                End If
            Else
                MsgBox "A Quantidade Solicita não pode ser Superior ao Saldo", vbCritical, "ATENÇÃO"
                'TxtVlQuantidade.SetFocus
            End If
        Else
            TxtVlQuantidade.Text = 0
        End If
    End If
End Sub
Public Sub subAtualizaVlTotal()
    LblValorTotal.Caption = 0
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
            LblValorTotal.Caption = CDbl(LblValorTotal.Caption) + _
                                (VFX_ITENS(XGI_INDICE, 3) * VFX_ITENS(XGI_INDICE, 4))
        End If
    Next
End Sub
