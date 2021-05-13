VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRM 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Requisição de Materiais"
   ClientHeight    =   5370
   ClientLeft      =   135
   ClientTop       =   510
   ClientWidth     =   9495
   Icon            =   "FrmRM.frx":0000
   LinkTopic       =   "Form1"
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
      TabIndex        =   29
      Top             =   4995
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
      TabIndex        =   30
      Top             =   4995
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
      Height          =   1980
      Left            =   480
      TabIndex        =   14
      Top             =   2280
      Visible         =   0   'False
      Width           =   7875
      _Version        =   65536
      _ExtentX        =   13891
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
         Left            =   4050
         TabIndex        =   28
         Top             =   1500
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
         Left            =   2760
         TabIndex        =   27
         Top             =   1500
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   6120
         TabIndex        =   25
         Text            =   "TxtVlQuantidadeItem"
         Top             =   720
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   7635
         _Version        =   65536
         _ExtentX        =   13467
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
            Bindings        =   "FrmRM.frx":000C
            Height          =   330
            Left            =   1920
            TabIndex        =   18
            Top             =   120
            Width           =   5220
            _ExtentX        =   9208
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
            TabIndex        =   17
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
            Left            =   7200
            TabIndex        =   19
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRM.frx":0027
            Picture         =   "FrmRM.frx":0479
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
            TabIndex        =   42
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
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   39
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
            TabIndex        =   38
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
            TabIndex        =   37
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
            TabIndex        =   36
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
            TabIndex        =   35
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
            TabIndex        =   34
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
            TabIndex        =   33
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
            TabIndex        =   31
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
            TabIndex        =   32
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
            TabIndex        =   16
            Top             =   165
            Width           =   765
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmRM.frx":058B
         Height          =   330
         Left            =   1920
         TabIndex        =   23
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
      Begin VB.Label LblValorUnitario 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValoUnitario"
         Enabled         =   0   'False
         Height          =   330
         Left            =   6120
         TabIndex        =   43
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label LblSaldoTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblSaldoTotal"
         Enabled         =   0   'False
         Height          =   330
         Left            =   1920
         TabIndex        =   21
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label LblSaldo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   300
         TabIndex        =   20
         Top             =   788
         Width           =   1560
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
         Left            =   1080
         TabIndex        =   22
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
         Left            =   5025
         TabIndex        =   26
         Top             =   1155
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
         Left            =   5010
         TabIndex        =   24
         Top             =   795
         Width           =   1050
      End
   End
   Begin Threed.SSFrame fraDevolucao 
      Height          =   4950
      Left            =   15
      TabIndex        =   0
      Top             =   -15
      Width           =   9480
      _Version        =   65536
      _ExtentX        =   16722
      _ExtentY        =   8731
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
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   1800
         TabIndex        =   8
         Top             =   975
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   60555265
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboCrDestino 
         Bindings        =   "FrmRM.frx":05B0
         Height          =   315
         Left            =   3120
         TabIndex        =   5
         Top             =   600
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_PCR"
         Text            =   "CboCrDestino"
      End
      Begin MSMask.MaskEdBox MskCrDestino 
         Height          =   315
         Left            =   1800
         TabIndex        =   4
         Top             =   600
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimpaCrDestino 
         Height          =   315
         Left            =   8640
         TabIndex        =   6
         Top             =   600
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRM.frx":05CB
         Picture         =   "FrmRM.frx":0A1D
      End
      Begin Threed.SSFrame FraItens 
         Height          =   3510
         Left            =   60
         TabIndex        =   9
         Top             =   1365
         Width           =   9375
         _Version        =   65536
         _ExtentX        =   16536
         _ExtentY        =   6191
         _StockProps     =   14
         Caption         =   " Itens da RM"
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
            Left            =   8355
            TabIndex        =   12
            Top             =   585
            Width           =   945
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
            Left            =   8355
            TabIndex        =   13
            Top             =   945
            Width           =   945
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
            Left            =   8355
            TabIndex        =   11
            Top             =   240
            Width           =   945
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   3180
            Left            =   60
            TabIndex        =   10
            Top             =   240
            Width           =   8235
            _ExtentX        =   14526
            _ExtentY        =   5609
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
            Columns(3).Caption=   "Qtd. Solicitada"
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
            Columns(13).Caption=   "Qtd. Excedente"
            Columns(13).DataField=   ""
            Columns(13).NumberFormat=   "###,##0.#0"
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(14)._VlistStyle=   0
            Columns(14)._MaxComboItems=   5
            Columns(14).Caption=   "StatusItem"
            Columns(14).DataField=   ""
            Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   15
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=15"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=5741"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=5662"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
            Splits(0)._ColumnProps(19)=   "Column(2).Width=900"
            Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=820"
            Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=74257"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=24540316"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=1799"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1720"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=74258"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=1746"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1667"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=74258"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5).AllowSizing=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=66064"
            Splits(0)._ColumnProps(50)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(51)=   "Column(5).AllowFocus=0"
            Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(53)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(57)=   "Column(6).AllowSizing=0"
            Splits(0)._ColumnProps(58)=   "Column(6)._ColStyle=66064"
            Splits(0)._ColumnProps(59)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(60)=   "Column(6).AllowFocus=0"
            Splits(0)._ColumnProps(61)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(62)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(63)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(64)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(65)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(66)=   "Column(7).AllowSizing=0"
            Splits(0)._ColumnProps(67)=   "Column(7)._ColStyle=66064"
            Splits(0)._ColumnProps(68)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(69)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(70)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(71)=   "Column(7)._MinWidth=93240864"
            Splits(0)._ColumnProps(72)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(73)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(74)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(75)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(76)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(77)=   "Column(8)._ColStyle=66064"
            Splits(0)._ColumnProps(78)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(79)=   "Column(8).AllowFocus=0"
            Splits(0)._ColumnProps(80)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(81)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(82)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(83)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(84)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(85)=   "Column(9).AllowSizing=0"
            Splits(0)._ColumnProps(86)=   "Column(9)._ColStyle=66064"
            Splits(0)._ColumnProps(87)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(88)=   "Column(9).AllowFocus=0"
            Splits(0)._ColumnProps(89)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(90)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(91)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(92)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(93)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(94)=   "Column(10).AllowSizing=0"
            Splits(0)._ColumnProps(95)=   "Column(10)._ColStyle=66064"
            Splits(0)._ColumnProps(96)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(97)=   "Column(10).AllowFocus=0"
            Splits(0)._ColumnProps(98)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(99)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(100)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(101)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(102)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(103)=   "Column(11).AllowSizing=0"
            Splits(0)._ColumnProps(104)=   "Column(11)._ColStyle=66064"
            Splits(0)._ColumnProps(105)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(106)=   "Column(11).AllowFocus=0"
            Splits(0)._ColumnProps(107)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(108)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(109)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(110)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(111)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(112)=   "Column(12).AllowSizing=0"
            Splits(0)._ColumnProps(113)=   "Column(12)._ColStyle=66064"
            Splits(0)._ColumnProps(114)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(115)=   "Column(12).AllowFocus=0"
            Splits(0)._ColumnProps(116)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(117)=   "Column(13).Width=1720"
            Splits(0)._ColumnProps(118)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(119)=   "Column(13)._WidthInPix=1640"
            Splits(0)._ColumnProps(120)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(121)=   "Column(13)._ColStyle=66066"
            Splits(0)._ColumnProps(122)=   "Column(13).WrapText=1"
            Splits(0)._ColumnProps(123)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(124)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(125)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(126)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(127)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(128)=   "Column(14)._ColStyle=66064"
            Splits(0)._ColumnProps(129)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(130)=   "Column(14).WrapText=1"
            Splits(0)._ColumnProps(131)=   "Column(14).Order=15"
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
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=86,.parent=43,.alignment=2,.locked=-1"
            _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=90,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=87,.parent=44"
            _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=88,.parent=45"
            _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=89,.parent=47"
            _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=94,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(54)  =   "Splits(0).Columns(4).HeadingStyle:id=91,.parent=44"
            _StyleDefs(55)  =   "Splits(0).Columns(4).FooterStyle:id=92,.parent=45"
            _StyleDefs(56)  =   "Splits(0).Columns(4).EditorStyle:id=93,.parent=47"
            _StyleDefs(57)  =   "Splits(0).Columns(5).Style:id=74,.parent=43,.wraptext=0"
            _StyleDefs(58)  =   "Splits(0).Columns(5).HeadingStyle:id=71,.parent=44"
            _StyleDefs(59)  =   "Splits(0).Columns(5).FooterStyle:id=72,.parent=45"
            _StyleDefs(60)  =   "Splits(0).Columns(5).EditorStyle:id=73,.parent=47"
            _StyleDefs(61)  =   "Splits(0).Columns(6).Style:id=78,.parent=43,.wraptext=0"
            _StyleDefs(62)  =   "Splits(0).Columns(6).HeadingStyle:id=75,.parent=44"
            _StyleDefs(63)  =   "Splits(0).Columns(6).FooterStyle:id=76,.parent=45"
            _StyleDefs(64)  =   "Splits(0).Columns(6).EditorStyle:id=77,.parent=47"
            _StyleDefs(65)  =   "Splits(0).Columns(7).Style:id=16,.parent=43,.wraptext=0"
            _StyleDefs(66)  =   "Splits(0).Columns(7).HeadingStyle:id=13,.parent=44"
            _StyleDefs(67)  =   "Splits(0).Columns(7).FooterStyle:id=14,.parent=45"
            _StyleDefs(68)  =   "Splits(0).Columns(7).EditorStyle:id=15,.parent=47"
            _StyleDefs(69)  =   "Splits(0).Columns(8).Style:id=66,.parent=43,.wraptext=0"
            _StyleDefs(70)  =   "Splits(0).Columns(8).HeadingStyle:id=63,.parent=44"
            _StyleDefs(71)  =   "Splits(0).Columns(8).FooterStyle:id=64,.parent=45"
            _StyleDefs(72)  =   "Splits(0).Columns(8).EditorStyle:id=65,.parent=47"
            _StyleDefs(73)  =   "Splits(0).Columns(9).Style:id=70,.parent=43,.wraptext=0"
            _StyleDefs(74)  =   "Splits(0).Columns(9).HeadingStyle:id=67,.parent=44"
            _StyleDefs(75)  =   "Splits(0).Columns(9).FooterStyle:id=68,.parent=45"
            _StyleDefs(76)  =   "Splits(0).Columns(9).EditorStyle:id=69,.parent=47"
            _StyleDefs(77)  =   "Splits(0).Columns(10).Style:id=102,.parent=43,.wraptext=0"
            _StyleDefs(78)  =   "Splits(0).Columns(10).HeadingStyle:id=99,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(10).FooterStyle:id=100,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(10).EditorStyle:id=101,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(11).Style:id=106,.parent=43,.wraptext=0"
            _StyleDefs(82)  =   "Splits(0).Columns(11).HeadingStyle:id=103,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(11).FooterStyle:id=104,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(11).EditorStyle:id=105,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(12).Style:id=110,.parent=43,.wraptext=0"
            _StyleDefs(86)  =   "Splits(0).Columns(12).HeadingStyle:id=107,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(12).FooterStyle:id=108,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(12).EditorStyle:id=109,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(13).Style:id=32,.parent=43,.alignment=1"
            _StyleDefs(90)  =   "Splits(0).Columns(13).HeadingStyle:id=29,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(13).FooterStyle:id=30,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(13).EditorStyle:id=31,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(14).Style:id=58,.parent=43"
            _StyleDefs(94)  =   "Splits(0).Columns(14).HeadingStyle:id=55,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(14).FooterStyle:id=56,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(14).EditorStyle:id=57,.parent=47"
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
      Begin VB.Label LblVlTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Left            =   6750
         TabIndex        =   48
         Top             =   1050
         Width           =   1005
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   7830
         TabIndex        =   47
         Top             =   990
         Width           =   1200
      End
      Begin VB.Label LblSolicitante 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblSolicitante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   4200
         TabIndex        =   45
         Top             =   240
         Width           =   4830
      End
      Begin VB.Label LblSolic 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Solicitante:"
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
         Left            =   3090
         TabIndex        =   44
         Top             =   315
         Width           =   1020
      End
      Begin VB.Label LblDtSolicitacao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data Solicitação:"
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
         Left            =   255
         TabIndex        =   7
         Top             =   1035
         Width           =   1485
      End
      Begin VB.Label LblCrDestino 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   600
         TabIndex        =   3
         Top             =   660
         Width           =   1140
      End
      Begin VB.Label LblNDocumento 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
      Begin VB.Label LblNumDoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblNumDoc"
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
         Left            =   1800
         TabIndex        =   2
         Top             =   240
         Width           =   1200
      End
   End
   Begin VB.Label LblCodCrOrigem 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LblCodCrOrigem"
      Enabled         =   0   'False
      Height          =   315
      Left            =   135
      TabIndex        =   46
      Top             =   4965
      Visible         =   0   'False
      Width           =   1200
   End
End
Attribute VB_Name = "FrmRM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Dim XFL_CODSAIDA            As Long         'ARMAZENA A CHAVE
Dim XFL_CODITEMSAIDA        As Long         'ARMAZENA CODIGO DO ITEM
Dim VFX_ITENS               As New XArray   'ARMAZENA OS ITENS DA DEVOLUCAO
Dim XFT_ITENSMATERIAIS      As String       'ARMAZENA TIPO DE MOVIMENTO - I- INCLUSÃO, A- ALTERACAO
Dim XFD_ULTIMASAIDA         As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFF_SLNORMATUAL         As Double
Dim XFF_SLDOAMATUAL         As Double
Dim XFF_SLCONMATUAL         As Double
Dim XFL_NUMORDEM            As Long
Dim XFF_MENORNORMAL         As Double       'armazenar o menor saldo NORMAL do material da data do movimento até a atual
Dim XFF_MENORDOADO          As Double       'armazenar o menor saldo DOADO do material da data do movimento até a atual
Dim XFF_MENORCONSIGNADO     As Double       'armazenar o menor saldo CONSIGNADO do material da data do movimento até a atual
Dim XFD_DATENTRADA          As Date             'DATA DA ENTRADA

Sub subPrepararPainel()
'PREPARA PAINEL INFORMATIVO DO MATERIAL
'Valores padrão
    PanCadItem.Height = 1980
    PanCadItem.Top = 1695
    PanCategoria.Height = 540
    LblSaldo.Top = 788
    LblSaldoTotal.Top = 720
    LblUnidade.Top = 1148
    CboUnidadeFornecimento.Top = 1080
    LblQuantidade.Top = 788
    TxtVlQuantidade.Top = 720
    LblVlUnitario.Top = 1148
    LblValorUnitario.Top = 1080
    CmdConfirmarItem.Top = 1500
    CmdSairItem.Top = 1500
    PanCadItem.Height = PanCadItem.Height + (pCategoriaNivel * 300)
    PanCadItem.Top = PanCadItem.Top - (pCategoriaNivel * 150)
    PanCategoria.Height = PanCategoria.Height + (pCategoriaNivel * 300)
    LblSaldo.Top = LblSaldo.Top + (pCategoriaNivel * 300)
    LblSaldoTotal.Top = LblSaldoTotal.Top + (pCategoriaNivel * 300)
    LblUnidade.Top = LblUnidade.Top + (pCategoriaNivel * 300)
    CboUnidadeFornecimento.Top = CboUnidadeFornecimento.Top + (pCategoriaNivel * 300)
    LblQuantidade.Top = LblQuantidade.Top + (pCategoriaNivel * 300)
    TxtVlQuantidade.Top = TxtVlQuantidade.Top + (pCategoriaNivel * 300)
    LblVlUnitario.Top = LblVlUnitario.Top + (pCategoriaNivel * 300)
    LblValorUnitario.Top = LblValorUnitario.Top + (pCategoriaNivel * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
    CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)

End Sub

Private Sub CboCrDestino_Change()
    If CboCrDestino.Text <> "" Then
        DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
        MskCrDestino.Mask = ""
        MskCrDestino.Text = DatCrDestino.Recordset!cere_cd_estruturado.Value
        MskCrDestino.Mask = pPCRmascara
    Else
        MskCrDestino.Mask = ""
        MskCrDestino.Text = ""
        MskCrDestino.Mask = pPCRmascara
    End If
End Sub
Private Sub CboMaterial_Change()
    Dim XLO_CATEGORIA   As adodb.Recordset
    Dim XLF_SALDOATUAL As Double
    Dim XLF_SALDODIA As Double
    Dim XLD_DATAMENORSALDO As Date
    Dim XLO_ITENS As adodb.Recordset
    Dim XLF_ITEMNORMAL       As Double
    Dim XLF_ITEMDOADO        As Double
    Dim XLF_ITEMCONSIGNADO   As Double
    
    If CboMaterial.Text <> "" Then

'DADOS DO MATERIAL
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000") & _
        "-" & DatMateriais.Recordset!mate_nr_Digito.Value

'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & _
            DatMateriais.Recordset!cate_cd_categoria.Value
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA!cate_cd_estruturado, _
            XLO_CATEGORIA!cate_cd_UltNivel.Value
        XLO_CATEGORIA.Close
        Set XLO_CATEGORIA = Nothing

        'Pegar o saldo disponível para este material nesta data
        
        XFF_MENORNORMAL = 0
        XFF_MENORDOADO = 0
        XFF_MENORCONSIGNADO = 0
        LblSaldoTotal.Caption = FunValMenorSaldo( _
                                    XFT_CODALMOXARIFADO, _
                                    DatMateriais.Recordset!mate_cd_Reduzido.Value, _
                                    4, _
                                    DtpDTMovimento.Value, _
                                    XFF_MENORNORMAL, _
                                    XFF_MENORDOADO, _
                                    XFF_MENORCONSIGNADO)
        
        If XFT_ITENSMATERIAIS = "A" And XInserir = "A" Then
            If TDBGrid1.Columns("Situacao").Value <> "I" Then
                XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_ordem = " & Str(XFL_NUMORDEM) & _
                          " AND mate_cd_Reduzido = " & TDBGrid1.Columns("CodReduzido").Value
                SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
                Do While Not XLO_ITENS.EOF
                    Select Case FunNulo(XLO_ITENS!itsa_cd_NaturezaItem.Value)
                        Case "N"
                            XLF_ITEMNORMAL = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                        Case "D"
                            XLF_ITEMDOADO = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                        Case "C"
                            XLF_ITEMCONSIGNADO = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                    End Select
                    XLO_ITENS.MoveNext
                Loop
                XLO_ITENS.Close
                Set XLO_ITENS = Nothing
                
                XFF_MENORNORMAL = XFF_MENORNORMAL + XLF_ITEMNORMAL
                XFF_MENORDOADO = XFF_MENORDOADO + XLF_ITEMDOADO
                XFF_MENORCONSIGNADO = XFF_MENORCONSIGNADO + XLF_ITEMCONSIGNADO
                LblSaldoTotal.Caption = XFF_MENORNORMAL + XFF_MENORDOADO + XFF_MENORCONSIGNADO
            End If
        End If
        LblSaldoTotal.Caption = FunFormtCasaDesc(LblSaldoTotal.Caption, 0)
        LblValorUnitario.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
                DatMateriais.Recordset!mate_cd_Reduzido.Value, 5, DtpDTMovimento.Value)
        LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)

'unidades de Fornecimento
        XFT_UNIITEM = ""
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset!mate_cd_Reduzido.Value
        subConectarControleDadosNV DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
        Call CboUnidadeFornecimento_Change

'habilita campos
        If CDbl(LblSaldoTotal.Caption) > 0 Then
            LblSaldo.Enabled = True
            LblSaldoTotal.Enabled = True
            LblUnidade.Enabled = True
            CboUnidadeFornecimento.Enabled = True
            LblQuantidade.Enabled = True
            TxtVlQuantidade.Enabled = True
            LblVlUnitario.Enabled = True
            LblValorUnitario.Enabled = True
            CmdConfirmarItem.Enabled = True
        Else
            LblSaldo.Enabled = False
            LblSaldoTotal.Enabled = False
            LblUnidade.Enabled = False
            CboUnidadeFornecimento.Enabled = False
            LblQuantidade.Enabled = False
            TxtVlQuantidade.Enabled = False
            LblVlUnitario.Enabled = False
            LblValorUnitario.Enabled = False
            CmdConfirmarItem.Enabled = False
        End If
    Else
        SubAjustaPainelCategoria "", pCategoriaNivel
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        CboUnidadeFornecimento.BoundText = ""
        LblSaldo.Enabled = False
        LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
        LblSaldoTotal.Enabled = False
        LblUnidade.Enabled = False
        CboUnidadeFornecimento.Enabled = False
        LblQuantidade.Enabled = False
        TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
        LblVlUnitario.Enabled = False
        LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
        LblValorUnitario.Enabled = False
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
                XLF_FATOR = 1 / XLF_QTNOVA
            End If
            LblValorUnitario.Caption = CDbl(LblValorUnitario.Caption) * XLF_FATOR
            LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)
            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) / XLF_FATOR
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub

Private Sub CmdAlterar_Click()
    Dim XLO_CONSITSA As adodb.Recordset
    Dim XLO_CONSIGNA As adodb.Recordset
    Dim XLT_MENSAGEM As String
    If VFX_ITENS(0, 0) <> Empty Then
        'Verifica se existe limitação para alteração do item
        XLT_MENSAGEM = ""
        If Left(TDBGrid1.Columns("StatusItem"), 1) = "1" Then
            XLT_MENSAGEM = "O item selecionado não pode ser alterado porque o material (com saldo em estoque) já foi entregue"
        End If
        If Left(TDBGrid1.Columns("StatusItem"), 1) <> "0" And Left(TDBGrid1.Columns("StatusItem"), 1) <> "" Then
            If XLT_MENSAGEM <> "" Then
                XLT_MENSAGEM = XLT_MENSAGEM & " e "
            Else
                XLT_MENSAGEM = "O item selecionado não pode ser alterado porque "
            End If
            If Left(TDBGrid1.Columns("StatusItem"), 1) = "1" Then
                XLT_MENSAGEM = "a solicitação de compra já foi analisada."
            Else
                XLT_MENSAGEM = "o processo de compra já foi concluido."
            End If
        End If
        If XLT_MENSAGEM <> "" Then
            XLT_MENSAGEM = XLT_MENSAGEM & "."
            MsgBox XLT_MENSAGEM, vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Sub
        End If
        'VERIFICA SE EXISTE CONSIGNACAO
        XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE mate_cd_reduzido=" & _
                  TDBGrid1.Columns("CodReduzido").Value & " AND sama_nr_Ordem=" & Chave
        SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
        If Not XLO_CONSITSA.EOF Then
            Do While Not XLO_CONSITSA.EOF
                XGT_SQL = "SELECT * FROM Consignacoes WHERE cons_nr_Ordem=" & _
                    XLO_CONSITSA!cons_nr_Ordem.Value
                SubQOpenRecordset XLO_CONSIGNA, XGT_SQL, Estatico
                If Not XLO_CONSIGNA.EOF Then
                    If XLO_CONSIGNA!cons_bl_Concluido.Value = "S" Then
                        MsgBox "Não é Possivel Alterar este Item, pois ele possui " & Chr(10) & _
                        "Quantidade Consignada que já foi Faturadas", vbCritical + _
                        vbApplicationModal + vbOKOnly, "ATENÇÃO"
                        
                        XLO_CONSIGNA.Close
                        Set XLO_CONSIGNA = Nothing
                        
                        XLO_CONSITSA.Close
                        Set XLO_CONSITSA = Nothing
                        
                        Exit Sub
                    End If
                End If
                XLO_CONSIGNA.Close
                Set XLO_CONSIGNA = Nothing
                
                XLO_CONSITSA.MoveNext
            Loop
            XLO_CONSITSA.Close
            Set XLO_CONSITSA = Nothing
            
        End If
        XFT_ITENSMATERIAIS = "A"
        TDBGrid1.Enabled = False
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        LblSaldoTotal.Caption = 0
        LblValorUnitario.Caption = 0
        TxtVlQuantidade.Text = 0
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido =" & _
                  TDBGrid1.Columns("CodReduzido").Value & " ORDER BY mate_tx_NomeGenerico"
        subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
        XFT_UNIITEM = ""
        CboMaterial.BoundText = ""
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
        CboMaterial.Enabled = False
        mskCodMaterial.Enabled = False
        LblCodMaterial.Enabled = False
        cmdLimpaMaterial.Enabled = False
        CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
        For XGI_INDICE = 0 To LblCategoria.UBound - 1
            LblCategoria(XGI_INDICE).Enabled = False
        Next
        LblValorUnitario.Caption = CDbl(TDBGrid1.Columns("Vl Unit.").Value)
        TxtVlQuantidade.Text = CDbl(TDBGrid1.Columns("Qtd. Solicitada").Value)
        TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdRetornar.Enabled = False
        LblSaldo.Enabled = True
        LblSaldoTotal.Enabled = True
        LblUnidade.Enabled = True
        CboUnidadeFornecimento.Enabled = True
        LblQuantidade.Enabled = True
        TxtVlQuantidade.Enabled = True
        LblVlUnitario.Enabled = True
        LblValorUnitario.Enabled = True
        CmdConfirmarItem.Enabled = True
        TxtVlQuantidade.SetFocus
    End If
End Sub
Private Sub CmdConfirmarItem_Click()
    Dim XLT_Natureza As String
    Dim XLF_EXCEDENTE As Double
    Dim XLF_QTDNORMAL As Double
    Dim XLF_QTDDOADO As Double
    Dim XLF_QTDCONSIGNADO As Double
    Dim XLF_QUANTIDADE As Double

'VERIFICA INFORMAÇÕES DOS ITENS
    mskCodMaterial.PromptInclude = False
    If Len(Trim((mskCodMaterial.Text))) = 0 Then
        MsgBox "O Material é Obrigatório", vbCritical, "ATENÇÃO"
        mskCodMaterial.PromptInclude = True
        mskCodMaterial.SetFocus
        Exit Sub
    End If
    mskCodMaterial.PromptInclude = True

'QUANTIDADES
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
    XLF_EXCEDENTE = 0
    If XInserir = "I" Then
        If CDbl(TxtVlQuantidade.Text) > CDbl(Trim(LblSaldoTotal.Caption)) Then
            If MsgBox("A Quantidade solicitada é Superior ao Saldo do Material. Será criada uma Solicitação de Compra automática. Confirma ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "ATENÇÃO") = vbNo Then
                TxtVlQuantidade.SetFocus
                Exit Sub
            End If
            XLF_EXCEDENTE = CDbl(TxtVlQuantidade.Text) - CDbl(Trim(LblSaldoTotal.Caption))
        End If
    Else
        If CDbl(TxtVlQuantidade.Text) > (CDbl(Trim(LblSaldoTotal.Caption))) Then
            If MsgBox("A Quantidade solicitada é Superior ao Saldo do Material. Será criada uma Solicitação de Compra automática. Confirma ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "ATENÇÃO") = vbNo Then
                TxtVlQuantidade.SetFocus
                Exit Sub
            End If
            XLF_EXCEDENTE = CDbl(TxtVlQuantidade.Text) - CDbl(Trim(LblSaldoTotal.Caption))
        End If
    End If

'VALOR UNITARIO
    If CDbl(Trim(LblValorUnitario.Caption)) = 0 Then
        MsgBox "Este Material não pode ser utilizado,  pois não possui Valor de Custo Médio", _
               vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If

'verifica se item ja cadastrado
    If XFT_ITENSMATERIAIS = "I" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, 6) = FunNulo(DatMateriais.Recordset!mate_cd_Reduzido.Value) Then
                If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                    MsgBox "Item Já Cadastrado", vbCritical + vbOKOnly, "ATENÇÃO"
                'Else
                '    MsgBox "Item já Cadastrado e Marcado para Exclusão", vbCritical, "ATENÇÃO"
                    Exit Sub
                End If
            End If
        Next
    End If
'SELECIONA A NATUREZA
'grava
    XLF_QTDNORMAL = 0
    XLF_QTDDOADO = 0
    XLF_QTDCONSIGNADO = 0
    XLF_QUANTIDADE = CDbl(TxtVlQuantidade.Text) - XLF_EXCEDENTE
    If XLF_QUANTIDADE > XFF_MENORNORMAL Then
        XLF_QTDNORMAL = XFF_MENORNORMAL
    Else
        XLF_QTDNORMAL = XLF_QUANTIDADE
    End If
    XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDNORMAL
    
    If XLF_QUANTIDADE > XFF_MENORDOADO Then
        XLF_QTDDOADO = XFF_MENORDOADO
    Else
        XLF_QTDDOADO = XLF_QUANTIDADE
    End If
    XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDDOADO
    
    If XLF_QUANTIDADE > XFF_MENORCONSIGNADO Then
        XLF_QTDCONSIGNADO = XFF_MENORCONSIGNADO
    Else
        XLF_QTDCONSIGNADO = XLF_QUANTIDADE
    End If
    XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDCONSIGNADO
    
    If XLF_QUANTIDADE > 0 Then
        MsgBox "Não existe saldo suficiente para este Movimento.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    If XFT_ITENSMATERIAIS = "I" Then
        subInsereRegistroVetor Array( _
            Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000-") & DatMateriais.Recordset!mate_nr_Digito.Value, _
            FunNulo(DatMateriais.Recordset!mate_tx_NomeGenerico.Value), _
            CboUnidadeFornecimento.BoundText, _
            TxtVlQuantidade.Text, _
            LblValorUnitario.Caption, _
            FunNulo(DatMateriais.Recordset!mate_cd_Estoque.Value), _
            FunNulo(DatMateriais.Recordset!mate_cd_Reduzido.Value), _
            XFT_ITENSMATERIAIS, _
            0, _
            FunNulo(DatMateriais.Recordset!cate_cd_categoria.Value), _
            XLF_QTDNORMAL, _
            XLF_QTDDOADO, _
            XLF_QTDCONSIGNADO, _
            CStr(XLF_EXCEDENTE), ""), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        TDBGrid1.Columns(2) = CboUnidadeFornecimento.BoundText
        TDBGrid1.Columns(3) = CDbl(TxtVlQuantidade.Text)
        TDBGrid1.Columns(4) = CDbl(LblValorUnitario.Caption)
        TDBGrid1.Columns(10) = XLF_QTDNORMAL
        TDBGrid1.Columns(11) = XLF_QTDDOADO
        TDBGrid1.Columns(12) = XLF_QTDCONSIGNADO
        TDBGrid1.Columns(13) = XLF_EXCEDENTE
        TDBGrid1.Columns(7) = XFT_ITENSMATERIAIS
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
    'On Error GoTo ErroExcluir
    Dim XLO_CONSITSA As adodb.Recordset
    Dim XLO_CONSIGNA As adodb.Recordset
    Dim XLT_MENSAGEM As String
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    
    If VFX_ITENS(0, 0) <> Empty Then
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
            'Verifica se existe limitação para alteração do item
            If XInserir = "A" Then
                XLT_MENSAGEM = ""
                If Left(TDBGrid1.Columns("StatusItem"), 1) = "1" Then
                    XLT_MENSAGEM = "O item selecionado não pode ser apagado porque o material (com saldo em estoque) já foi entregue"
                End If
                If Right(TDBGrid1.Columns("StatusItem"), 1) <> "0" And Right(TDBGrid1.Columns("StatusItem"), 1) <> "" Then
                    If XLT_MENSAGEM <> "" Then
                        XLT_MENSAGEM = XLT_MENSAGEM & " e "
                    Else
                        XLT_MENSAGEM = "O item selecionado não pode ser apagado porque "
                    End If
                    If Right(TDBGrid1.Columns("StatusItem"), 1) = "1" Then
                        XLT_MENSAGEM = "a solicitação de compra já foi analisada."
                    Else
                        XLT_MENSAGEM = "o processo de compra já foi concluído."
                    End If
                End If
                If XLT_MENSAGEM <> "" Then
                    XLT_MENSAGEM = XLT_MENSAGEM & "."
                    MsgBox XLT_MENSAGEM, vbCritical + vbOKOnly, "ATENÇÃO"
                    Exit Sub
                End If
                'VERIFICA SE EXISTE CONSIGNACAO
                XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE mate_cd_reduzido=" & _
                          TDBGrid1.Columns("CodReduzido").Value & " AND sama_nr_Ordem=" & XFL_NUMORDEM
                SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                If Not XLO_CONSITSA.EOF Then
                    Do While Not XLO_CONSITSA.EOF
                        XGT_SQL = "SELECT * FROM Consignacoes WHERE cons_nr_Ordem=" & _
                        XLO_CONSITSA!cons_nr_Ordem.Value
                        SubQOpenRecordset XLO_CONSIGNA, XGT_SQL, Estatico
                        If Not XLO_CONSIGNA.EOF Then
                            If XLO_CONSIGNA!cons_bl_Concluido.Value = "S" Then
                                MsgBox "Não é Possivel Excluir este Item, pois ele possui Quantidade " & Chr(10) & _
                                "Consignada que já foi Faturada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
                                
                                XLO_CONSIGNA.Close
                                Set XLO_CONSIGNA = Nothing
                                
                                XLO_CONSITSA.Close
                                Set XLO_CONSITSA = Nothing
                                
                                Exit Sub
                            End If
                        End If
                        
                        XLO_CONSIGNA.Close
                        Set XLO_CONSIGNA = Nothing
                        
                        XLO_CONSITSA.MoveNext
                    Loop
                    XLO_CONSITSA.Close
                    Set XLO_CONSITSA = Nothing
                    
                End If
            End If
            If MsgBox("Confirma Exclusão ?", vbYesNo + vbQuestion + _
               vbApplicationModal + vbDefaultButton2, "EXCLUSÃO") = vbYes Then
                If TDBGrid1.Columns("Situacao").Text <> "I" And XInserir <> "I" Then
                    TDBGrid1.Columns("Situacao").Text = "E"
                    TDBGrid1.Update
                Else
                    subRemoveRegistroVetor VFX_ITENS, TDBGrid1
                End If
            End If
        Else
            For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
                If TDBGrid1.row <> XGI_INDICE Then
                    If VFX_ITENS(XGI_INDICE, 6) = TDBGrid1.Columns("CodReduzido") And _
                       VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                        MsgBox "Já Existe um Item Cadadastra com Este material, " & _
                        "Ele não pode ser Recuperado", vbInformation + vbOKOnly, "ATENÇÃO"
                        Exit Sub
                    End If
                End If
            Next
            '===================================================================================================
            'CHECA SALDO PARA POSSIBILITAR RECUPERAÇÃO DO CONSUMO
            XLF_QTDNORMAL = CDbl(TDBGrid1.Columns("QTSNormal"))
            XLF_QTDDOADO = CDbl(TDBGrid1.Columns("QTSDoacao"))
            XLF_QTDCONSIGNADO = CDbl(TDBGrid1.Columns("QTSConsignacao"))
            If funChecaSaldo("S", _
                             DtpDTMovimento.Value, _
                             DtpDTMovimento.Value, _
                             XFT_CODALMOXARIFADO, _
                             CLng(XFL_NUMORDEM), _
                             TDBGrid1.Columns("Cod. Material"), _
                             TDBGrid1.Columns("Nome Generico"), _
                             TDBGrid1.Columns("Un. Forn"), _
                             TDBGrid1.Columns("CodReduzido"), _
                             XLF_QTDNORMAL, _
                             XLF_QTDDOADO, _
                             XLF_QTDCONSIGNADO) Then
                Exit Sub
            End If
            '===================================================================================================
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
'variaveis
    Dim XLT_LISTAMAT As String

'preparação da tela
    XFT_ITENSMATERIAIS = "I"
    XFT_UNIITEM = ""
    SubAjustaPainelCategoria "", pCategoriaNivel
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    LblSaldo.Enabled = False
    LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
    LblSaldoTotal.Enabled = False
    LblUnidade.Enabled = False
    CboUnidadeFornecimento.Enabled = False
    LblQuantidade.Enabled = False
    TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
    TxtVlQuantidade.Enabled = False
    LblVlUnitario.Enabled = False
    LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
    CmdConfirmarItem.Enabled = False
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
            XLT_LISTAMAT = XLT_LISTAMAT & VFX_ITENS(XGI_INDICE, 6)
            If XGI_INDICE < VFX_ITENS.UpperBound(1) Then
                XLT_LISTAMAT = XLT_LISTAMAT & ","
            End If
        End If
    Next
'=======================================================================================================================
'MATERIAIS - combo
    If FunNulo(XLT_LISTAMAT) = "" Then
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
    Else
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido not in (" & _
                  XLT_LISTAMAT & ") ORDER BY mate_tx_NomeGenerico"
    End If
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    CboMaterial.BoundText = ""
    CboMaterial.Enabled = True
    mskCodMaterial.Enabled = True
    LblCodMaterial.Enabled = True
    For XGI_INDICE = 0 To LblCategoria.UBound - 1
        LblCategoria(XGI_INDICE).Enabled = True
    Next
'=======================================================================================================================
'saldos
    CboUnidadeFornecimento.BoundText = ""
    fraDevolucao.Enabled = False
    CmdGravar.Enabled = False
    CmdRetornar.Enabled = False
    mskCodMaterial.SetFocus
End Sub
Private Sub CmdLimpaCrDestino_Click()
    CboCrDestino.BoundText = ""
End Sub

Private Sub CmdLimpaMaterial_Click()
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

Private Sub DtpDTMovimento_Change()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    Dim XLF_EXCEDENTE As Double
    Dim XLF_QUANTIDADE As Double
    Dim XLO_ITENS As adodb.Recordset
    Dim XLF_ITEMNORMAL       As Double
    Dim XLF_ITEMDOADO        As Double
    Dim XLF_ITEMCONSIGNADO   As Double
'CHECA SALDO DO MATERIAL
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
            'Pegar o saldo disponível para este material nesta data
            XFF_MENORNORMAL = 0
            XFF_MENORDOADO = 0
            XFF_MENORCONSIGNADO = 0
            LblSaldoTotal.Caption = FunValMenorSaldo( _
                                        XFT_CODALMOXARIFADO, _
                                        VFX_ITENS(XGI_INDICE, 6), _
                                        4, _
                                        DtpDTMovimento.Value, _
                                        XFF_MENORNORMAL, _
                                        XFF_MENORDOADO, _
                                        XFF_MENORCONSIGNADO)
            
            If XInserir = "A" Then
                If VFX_ITENS(XGI_INDICE, 7) <> "I" And XFD_DATENTRADA <= DtpDTMovimento.Value Then
                    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_ordem = " & Str(XFL_NUMORDEM) & _
                              " AND mate_cd_Reduzido = " & CStr(VFX_ITENS(XGI_INDICE, 6))
                    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
                    Do While Not XLO_ITENS.EOF
                        Select Case FunNulo(XLO_ITENS!itsa_cd_NaturezaItem.Value)
                            Case "N"
                                XLF_ITEMNORMAL = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                            Case "D"
                                XLF_ITEMDOADO = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                            Case "C"
                                XLF_ITEMCONSIGNADO = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                        End Select
                        XLO_ITENS.MoveNext
                    Loop
                    
                    XLO_ITENS.Close
                    Set XLO_ITENS = Nothing
                    
                    XFF_MENORNORMAL = XFF_MENORNORMAL + XLF_ITEMNORMAL
                    XFF_MENORDOADO = XFF_MENORDOADO + XLF_ITEMDOADO
                    XFF_MENORCONSIGNADO = XFF_MENORCONSIGNADO + XLF_ITEMCONSIGNADO
                    LblSaldoTotal.Caption = XFF_MENORNORMAL + XFF_MENORDOADO + XFF_MENORCONSIGNADO
                End If
            End If
            XLF_QTDNORMAL = 0
            XLF_QTDDOADO = 0
            XLF_QTDCONSIGNADO = 0
            If CDbl(LblSaldoTotal.Caption) < VFX_ITENS(XGI_INDICE, 3) Then
                XLF_EXCEDENTE = VFX_ITENS(XGI_INDICE, 3) - CDbl(LblSaldoTotal.Caption)
            Else
                XLF_EXCEDENTE = 0
            End If
            XLF_QUANTIDADE = VFX_ITENS(XGI_INDICE, 3) - XLF_EXCEDENTE
            If XLF_QUANTIDADE > XFF_MENORNORMAL Then
                XLF_QTDNORMAL = XFF_MENORNORMAL
            Else
                XLF_QTDNORMAL = XLF_QUANTIDADE
            End If
            XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDNORMAL
            
            If XLF_QUANTIDADE > XFF_MENORDOADO Then
                XLF_QTDDOADO = XFF_MENORDOADO
            Else
                XLF_QTDDOADO = XLF_QUANTIDADE
            End If
            XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDDOADO
            
            If XLF_QUANTIDADE > XFF_MENORCONSIGNADO Then
                XLF_QTDCONSIGNADO = XFF_MENORCONSIGNADO
            Else
                XLF_QTDCONSIGNADO = XLF_QUANTIDADE
            End If
            XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDCONSIGNADO
            
            If XLF_QUANTIDADE > 0 Then
                MsgBox "Não existe saldo suficiente para este Movimento.", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            
            VFX_ITENS(XGI_INDICE, 10) = XLF_QTDNORMAL
            VFX_ITENS(XGI_INDICE, 11) = XLF_QTDDOADO
            VFX_ITENS(XGI_INDICE, 12) = XLF_QTDCONSIGNADO
            VFX_ITENS(XGI_INDICE, 13) = XLF_EXCEDENTE
            '===================================================================================================
'            XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, 10)
'            XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, 11)
'            XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, 12)
'            If funChecaSaldo("S", _
'                             DtpDTMovimento.Value, _
'                             DtpDTMovimento.Value, _
'                             XFT_CODALMOXARIFADO, _
'                             CLng(XFL_NUMORDEM), _
'                             VFX_ITENS(XGI_INDICE, 0), _
'                             VFX_ITENS(XGI_INDICE, 1), _
'                             VFX_ITENS(XGI_INDICE, 2), _
'                             VFX_ITENS(XGI_INDICE, 6), _
'                             XLF_QTDNORMAL, _
'                             XLF_QTDDOADO, _
'                             XLF_QTDCONSIGNADO) Then
'                Exit Sub
'            End If
            '===================================================================================================
        End If
    Next
    TDBGrid1.Refresh
    TDBGrid1.SetFocus
End Sub


'Carregando Formulario
Private Sub Form_Load()
'VARIAVEIS
    Dim XLO_SAIDA As adodb.Recordset
    
    Set Formulario = FrmRM

'SELECIONA DADOS DO ALMOXARIFADOS ORIGEM
'    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
'              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
'    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
'    LblCodCrOrigem.Caption = XLO_SAIDA!cere_cd_estruturado.Value
'    LblCodCrOrigem.Enabled = False
'    XLO_SAIDA.Close

'SELECIONA CENTRO DE CUSTOS DESTINO
    XGT_SQL = "SELECT * FROM CentroResultados WHERE " & _
              "empr_cd_empresa=" & PCodEmpresa & " AND cere_tx_status = 'A' AND cere_tx_Tipo = 'A' ORDER BY cere_tx_Descricao"
    subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico

'PREPARA PAINEL INFORMATIVO DO MATERIAL
'Valores padrão
    Call subPrepararPainel
    
'PEGA ULTIMA
    XGT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE CrOrigem='" & _
              XFT_CODALMOXARIFADO & "' AND sama_cd_NaturezaDocumento='" & _
              XGT_ESTOQUESAIDA & "' ORDER BY sama_dt_Saida DESC"
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        XFD_ULTIMASAIDA = XLO_SAIDA!sama_dt_Saida.Value
    Else
        XFD_ULTIMASAIDA = Date
    End If
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    
    
    If XInserir = "I" Then
        Me.Caption = Me.Caption & " - Inclusão"
        XFL_CODSAIDA = Chave
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        Me.Caption = Me.Caption & " - Alteração"
        XFL_CODSAIDA = Chave
        subPreencheCampos
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    Dim XLL_TOP As Long
'Ajusta painel principal
    LblNumdoc.Caption = ""
    LblNumdoc.Visible = False
    LblNDocumento.Visible = False
    LblSolic.Left = 705
    LblSolicitante.Left = 1800
    LblSolicitante.Caption = XGT_USUARIO
    If XGL_CODPCR = 0 Then
        CboCrDestino.BoundText = ""
    Else
        CboCrDestino.BoundText = XGL_CODPCR
        If CboCrDestino.Text <> "" Then DatCrDestino.Recordset.Bookmark = CboCrDestino.SelectedItem
    End If
    
    XFL_NUMORDEM = -1
    DtpDTMovimento.Value = Date
    LblValorTotal.Caption = FunFormtCasaDesc("0", 0)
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
    Dim XLO_SAIDA   As adodb.Recordset
    Dim XLO_ITENS   As adodb.Recordset
    Dim XLO_ITENSSAIDA   As adodb.Recordset
    Dim XLT_CAR1    As String
    Dim XLT_CAR2    As String
    
'INICIA VETOR E GRID
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    
'SELECIONA A SAIDA
    XGT_SQL = "SELECT * FROM ConsESTTelaRMs WHERE rema_cd_Codigo =" & Chave
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        LblNumdoc.Caption = XLO_SAIDA!rema_cd_Codigo
        LblSolicitante.Caption = XLO_SAIDA!Solicitante
        CboCrDestino.BoundText = XLO_SAIDA!cere_cd_PcrDestino
        MskCrDestino.Enabled = False
        CboCrDestino.Enabled = False
        CmdLimpaCrDestino.Enabled = False
        DtpDTMovimento.Value = FunNulo(XLO_SAIDA!rema_dt_Solicitacao)
        XFD_DATENTRADA = DtpDTMovimento.Value
        'DtpDTMovimento.Enabled = False
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensRM WHERE rema_cd_codigo = " & Chave & _
                  " ORDER BY rema_cd_codigo, mate_cd_Reduzido"
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        If XLO_ITENS.RecordCount > 0 Then
            XLO_ITENS.MoveFirst
            Do While Not XLO_ITENS.EOF
                If XLL_CODMATATUAL <> XLO_ITENS!mate_cd_Reduzido.Value Then
                    XLT_CODMATERIAL = Format(XLO_ITENS!mate_cd_Reduzido.Value, "00000") & "-" _
                                           & XLO_ITENS!mate_nr_Digito.Value
                    If VFX_ITENS(0, 0) = Empty Then
                        XGI_INDICE = 0
                    Else
                        VFX_ITENS.Insert 1, VFX_ITENS.UpperBound(1) + 1
                        XGI_INDICE = VFX_ITENS.UpperBound(1)
                    End If
                    XLL_CODMATATUAL = XLO_ITENS!mate_cd_Reduzido.Value
                End If
                VFX_ITENS(XGI_INDICE, 0) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!mate_tx_NomeGenerico.Value)
                VFX_ITENS(XGI_INDICE, 2) = FunNulo(XLO_ITENS!unfo_cd_UnidadeFornecimento.Value)
                VFX_ITENS(XGI_INDICE, 3) = CDbl(VFX_ITENS(XGI_INDICE, 3)) + _
                    CDbl(FunNuloVal(XLO_ITENS!itrm_nr_Quantidade.Value))
                VFX_ITENS(XGI_INDICE, 4) = FunNulo(XLO_ITENS!itrm_vl_ValorUnitario.Value)
                VFX_ITENS(XGI_INDICE, 5) = FunNulo(XLO_ITENS!mate_cd_Estoque.Value)
                VFX_ITENS(XGI_INDICE, 6) = FunNulo(XLO_ITENS!mate_cd_Reduzido.Value)
                VFX_ITENS(XGI_INDICE, 7) = ""
                
                VFX_ITENS(XGI_INDICE, 8) = FunNuloVal(XLO_ITENS!itrm_cd_codigo.Value)
                VFX_ITENS(XGI_INDICE, 9) = FunNuloVal(XLO_ITENS!cate_cd_categoria.Value)
                
                'Quantidade excedente
                'Fazer Status = 'N' para não permitir alterar itens que já tenham sido
                'entregues ou itens de solicitações que já tenham sido analisadas
                ' 00 - pode ser alterado
                ' 10 - não pode ser alterado porque o material já foi entregue
                ' 11 - entregue e solicitação já foi analisada
                ' 12 - entregue e processo de compras concluido
                XLT_CAR1 = "0"
                XLT_CAR2 = "0"
                If Not IsNull(XLO_ITENS!irsm_dt_Atendimento) Then
                    XLT_CAR1 = "1"
                End If
                If Not IsNull(XLO_ITENS!irms_dt_Atendimento) Then
                    XLT_CAR2 = "2"
                ElseIf XLO_ITENS!itso_tx_Status <> "S01" Then
                    XLT_CAR2 = "1"
                End If
                VFX_ITENS(XGI_INDICE, 14) = XLT_CAR1 & XLT_CAR2
                'Pegar os valores distribuídos pela Natureza do item
                If Not IsNull(XLO_ITENS!sama_nr_Ordem) Then
                    XFL_NUMORDEM = FunNulo(XLO_ITENS!sama_nr_Ordem)
                Else
                    XFL_NUMORDEM = -1
                End If
                XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_ordem = " & Str(XFL_NUMORDEM) & _
                          " AND mate_cd_Reduzido = " & FunNulo(XLO_ITENS!mate_cd_Reduzido.Value)
                SubQOpenRecordset XLO_ITENSSAIDA, XGT_SQL, Estatico
                VFX_ITENS(XGI_INDICE, 10) = 0
                VFX_ITENS(XGI_INDICE, 11) = 0
                VFX_ITENS(XGI_INDICE, 12) = 0
                VFX_ITENS(XGI_INDICE, 13) = CDbl(VFX_ITENS(XGI_INDICE, 13)) + _
                    CDbl(FunNuloVal(XLO_ITENS!QtdExcedente.Value))
                Do While Not XLO_ITENSSAIDA.EOF
                    Select Case FunNulo(XLO_ITENSSAIDA!itsa_cd_NaturezaItem.Value)
                        Case "N"
                            VFX_ITENS(XGI_INDICE, 10) = FunNuloVal(XLO_ITENSSAIDA!itsa_vl_QuantSaida.Value)
                        Case "D"
                            VFX_ITENS(XGI_INDICE, 11) = FunNuloVal(XLO_ITENSSAIDA!itsa_vl_QuantSaida.Value)
                        Case "C"
                            VFX_ITENS(XGI_INDICE, 12) = FunNuloVal(XLO_ITENSSAIDA!itsa_vl_QuantSaida.Value)
                    End Select
                    XLO_ITENSSAIDA.MoveNext
                Loop
                
                XLO_ITENSSAIDA.Close
                Set XLO_ITENSSAIDA = Nothing
                
                XLO_ITENS.MoveNext
            Loop
            TDBGrid1.ReBind
        End If
        
        XLO_ITENS.Close
        Set XLO_ITENS = Nothing
        
        Call subAtualizaVlTotal
    End If
    Screen.MousePointer = vbDefault
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
'TRATAMENTO DE ERRO
    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLO_SAIDA               As adodb.Recordset  'QUERY QUE ARMAZENA A SAIDA
    Dim XLO_ITSAIDA             As adodb.Recordset  'QUERY QUE ARMAZENA OS ITENS DE SAIDA
    Dim XLI_INDNATU             As Integer          'ARMAZENA INDICE DE PESQUISA DA NATUREZA
    Dim XLT_NATITEM             As String           'ARMAZENA A NATURAZA DO ITEM
    Dim XLI_NATUIND             As Integer          '
    Dim XLO_CONSITSA            As adodb.Recordset
    Dim VLX_ITENS               As New XArray
    Dim XLO_CONSIGNACAO         As adodb.Recordset
    Dim XLF_SAIDA               As Double
    Dim VLX_LTCONSIGNACAO       As New XArrayDB
    Dim XLI_INDICE              As Integer
    Dim XLI_NCONSG              As Integer
    Dim XLF_SLCONSIGNADO        As Double
    Dim XLF_NOVASAIDA           As Double
    Dim XLL_CODITEMSAIDA        As Long
    Dim XLF_QTDESTOQUE          As Double           'Quantidade máxima que será atendida pelo almoxarifado
    Dim XLB_EXISTEEXCEDENTE     As Boolean          'Identificar se existe item excedente para gravação da Solicitação de Compra
    Dim XLB_EXISTESAIDA         As Boolean          'Identificar se existe saída de materiais
    Dim XLO_ITENSRMSM           As adodb.Recordset
    Dim XLL_CODITEM             As Long             'Código do item da RM para gravar relacionamentos
    Dim XLO_SOLICITACOES        As adodb.Recordset
    Dim XLL_CODSOLICITACAO      As Long             'cÓDIGO DA NOVA sOLICITACAO CADASTRADA
    Dim XLF_QTDNATUREZA         As Double
    Dim valorXLF_QTDNATUREZA    As Double           'Variável criada em 13/05/08 - Patrícia
                            
    
    'Dim XLO_ENTRADA         As ADODB.Recordset
    'Dim XLO_ITENTRADA       As ADODB.Recordset

'CHECAGEM DAS INFORMAÇÕES
    If funChecarCampos Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    Conexao.BeginTrans

'GRAVA A SAIDA DO MATERIAL
    If XInserir = "I" Then
    'INCLUSAO
        XGT_SQL = "SELECT * FROM RequisicoesMateriais WHERE rema_cd_Codigo = -1"
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
'DADOS DA NOTA
        XLO_SAIDA!rema_cd_Codigo = FunChecarNumRM()
        XLO_SAIDA!rema_dt_Solicitacao.Value = DtpDTMovimento.Value
        XLO_SAIDA!cere_cd_PcrOrigem.Value = XFT_CODALMOXARIFADO
        XLO_SAIDA!cere_cd_PcrDestino.Value = DatCrDestino.Recordset!cere_cd_PCR.Value
    Else
    'ALTERAÇÃO
        XGT_SQL = "SELECT * FROM RequisicoesMateriais WHERE rema_cd_Codigo = " & Str(Chave)
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
'VALORES
    XLO_SAIDA!func_cd_Solicitante.Value = func_cd_operador
    XLO_SAIDA.Update

'SELECIONA O NUMERO DA SAIDA PARA ARMAZENA NO NUMERO DA NOTA FISCAL
    Chave = XLO_SAIDA!rema_cd_Codigo.Value
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
'    LblNumDoc.Caption = Format(XFL_CODSAIDA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
'    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
'              LblNumDoc.Caption & "' WHERE sama_nr_Ordem= " & XFL_CODSAIDA
'    Conexao.Execute XGT_SQL

    XLB_EXISTEEXCEDENTE = False
    XLB_EXISTESAIDA = False
    
'*************************************************************
'07/2006 trecho de código transferido para permitir o cálculo do saldo
'de todos os itens de materiais, inclusive do item excluido
'ARMAZENA OS ITENS NA ARRAY, CASO SEJA EFETUADO O CALCULO RETROATIVO
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = (select sama_nr_Ordem from saidamateriais where sama_nr_requisicao = '" & XFL_CODSAIDA & "')"
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Estatico
    VLX_ITENS.ReDim 0, XLO_ITSAIDA.RecordCount - 1, 0, 14
    XGI_INDICE = -1
    Do While Not XLO_ITSAIDA.EOF
        XGI_INDICE = XGI_INDICE + 1
        XLL_CODITEM = XLO_ITSAIDA!mate_cd_Reduzido.Value
        XLT_NATITEM = XLO_ITSAIDA!itsa_cd_NaturezaItem.Value
        VLX_ITENS(XGI_INDICE, 9) = XLL_CODITEM
        VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
        XLO_ITSAIDA.MoveNext
    Loop
    XLO_ITSAIDA.Close
    Set XLO_ITSAIDA = Nothing
'*************************************************************
    
'GRAVA ITENS DA RM
    'XGT_SQL = "SELECT * FROM ItensRM " 'Traz toda a tabela de ItensRM ?!?!?! Filtrei abaixo apenas a RM em questão
    XGT_SQL = "SELECT * FROM ItensRM WHERE rema_cd_codigo = " & Str(Chave) & ""
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Dinamico
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        'VERIFICA SE ITEM FOI EXCLUIDO
        'XGT_SQL = "rema_cd_codigo = " & Str(Chave) & " AND mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6)
        'XGT_SQL = " mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6)
        If XLO_ITSAIDA.RecordCount > 0 Then
            'XLO_ITSAIDA.Filter = XGT_SQL
            XLO_ITSAIDA.MoveFirst
            XLO_ITSAIDA.Find "mate_cd_Reduzido =" & VFX_ITENS(XGI_INDICE, 6)
        End If
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then '<> Excluido
             'If XLO_ITSAIDA.RecordCount = 0 Then
             If VFX_ITENS(XGI_INDICE, 7) = "I" Then
                 XLO_ITSAIDA.AddNew
                 XLO_ITSAIDA!rema_cd_Codigo.Value = Chave
                 XLO_ITSAIDA!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
             End If
             XLO_ITSAIDA!unfo_cd_UnidadeFornecimento.Value = VFX_ITENS(XGI_INDICE, 2)
             XLO_ITSAIDA!itrm_nr_Quantidade.Value = CDbl(VFX_ITENS(XGI_INDICE, 3))
             XLO_ITSAIDA!itrm_vl_ValorUnitario.Value = CDbl(VFX_ITENS(XGI_INDICE, 4))
             XLO_ITSAIDA.Update
             XLL_CODITEM = XLO_ITSAIDA!itrm_cd_codigo
             'Gravar itens de relacionamentos com SAIDAS e SOLICITAÇÕES
             'Solicitacoes
             If CDbl(VFX_ITENS(XGI_INDICE, 13)) > 0 Then
                If Not XLB_EXISTEEXCEDENTE Then
                    XLB_EXISTEEXCEDENTE = True
                    XGT_SQL = "SELECT * FROM ItensRMSolicitacoes WHERE itrm_cd_codigo = " & CStr(XLL_CODITEM)
                    SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Estatico
                    If XLO_ITENSRMSM.EOF Then
                        XLL_CODSOLICITACAO = -1
                    Else
                        XLL_CODSOLICITACAO = XLO_ITENSRMSM!soli_cd_codigo
                    End If
                    
                    XLO_ITENSRMSM.Close
                    Set XLO_ITENSRMSM = Nothing
                    
                    If XLL_CODSOLICITACAO = -1 Then
                        'Abre o banco de Dados
                        SubQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = -1", Dinamico
                        XLO_SOLICITACOES.AddNew
                        XLO_SOLICITACOES!soli_tx_Status = "S01"
                        'Os campos que só serão gravados uma vez podem ser colocados aqui
                    Else    'Alteração
                        SubQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = " & XLL_CODSOLICITACAO, Dinamico
                    End If
                    XLO_SOLICITACOES!cere_cd_PCR = XFT_CODALMOXARIFADO
                    XLO_SOLICITACOES!func_cd_Solicitante = func_cd_operador
                    XLO_SOLICITACOES!soli_dt_Solicitacao = DtpDTMovimento.Value
                    XLO_SOLICITACOES!soli_tx_Descricao = "Material excedente solicitado a partir da Requisição de Material Nº " & Str(Chave)
                    XLO_SOLICITACOES!soli_me_Justificativa = "Atender ao excedente da RM Nº " & Str(Chave)
                    'If ChkAutorizado.Value = 1 Or ChkNaoAutorizado.Value = 1 Then
                    '    XLO_SOLICITACOES!func_cd_Autorizador = func_cd_operador
                    '    XLO_SOLICITACOES!soli_dt_Retorno = Format(TxtDtAutorizacao.Text, "dd/mm/yyyy")
                    '    XLO_SOLICITACOES!soli_me_DescNAprov = FunNulo(TxtJustificativaNAprov.Text)
                    'End If
                    XLO_SOLICITACOES.Update
                    XLL_CODSOLICITACAO = XLO_SOLICITACOES!soli_cd_codigo
                    XLO_SOLICITACOES.Close
                    Set XLO_SOLICITACOES = Nothing
                End If
                'Gravar dados dos Itens
                XGT_SQL = "SELECT * FROM ItensSolicitacoes " & _
                            "WHERE soli_cd_codigo = " & CStr(XLL_CODSOLICITACAO) & " AND " & _
                                  "mate_cd_reduzido = " & CStr(VFX_ITENS(XGI_INDICE, 6))
                SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Dinamico
                If XLO_ITENSRMSM.EOF Then
                    XLO_ITENSRMSM.AddNew
                    XLO_ITENSRMSM!soli_cd_codigo.Value = XLL_CODSOLICITACAO
                    XLO_ITENSRMSM!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
                    XLO_ITENSRMSM!unfo_cd_UnidadeFornecimento.Value = VFX_ITENS(XGI_INDICE, 2)
                    XLO_ITENSRMSM!itso_tx_Status.Value = "S01"
                End If
                XLO_ITENSRMSM!itso_nr_Quantidade.Value = CDbl(VFX_ITENS(XGI_INDICE, 13))
                XLO_ITENSRMSM.Update
                XLO_ITENSRMSM.Close
                Set XLO_ITENSRMSM = Nothing
                
'                subGravaManutencaoVetor "ItensSolicitacoes", _
'                     Array("mate_cd_Reduzido", "unfo_cd_UnidadeFornecimento", _
'                           "itso_nr_Quantidade", "soli_cd_Codigo"), _
'                     Array("N", "T", "N", "N"), 4, Array(6, 2, 13), Str(XLL_CODSOLICITACAO), VFX_ITENS, TDBGrid1, 7, Array(0, 3)
                'Gravar o Status nos itens
'                XGT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = 'S01' WHERE soli_cd_Codigo = " & Str(XLL_CODSOLICITACAO)
'                Conexao.Execute XGT_SQL
                'Gravar o item no arquivo de relacionamento
                XGT_SQL = "SELECT * FROM ItensRMSolicitacoes WHERE itrm_cd_codigo = " & CStr(XLL_CODITEM)
                SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Dinamico
                If XLO_ITENSRMSM.EOF Then
                     XLO_ITENSRMSM.AddNew
                     XLO_ITENSRMSM!itrm_cd_codigo.Value = XLL_CODITEM
                     XLO_ITENSRMSM!soli_cd_codigo.Value = XLL_CODSOLICITACAO
                     XLO_ITENSRMSM!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
                 End If
                 XLO_ITENSRMSM!irms_nr_Quantidade.Value = CDbl(VFX_ITENS(XGI_INDICE, 13))
                 XLO_ITENSRMSM.Update
                 
                 XLO_ITENSRMSM.Close
                 Set XLO_ITENSRMSM = Nothing
                 
             Else
                'Apagar as solicitações previamente criadas e que, se houver alteração
                'de quantidade, não seja mais necessária
                XGT_SQL = "SELECT * FROM ItensRMSolicitacoes WHERE itrm_cd_codigo = " & CStr(XLL_CODITEM)
                SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Estatico
                If XLO_ITENSRMSM.EOF Then
                    XLL_CODSOLICITACAO = -1
                Else
                    XLL_CODSOLICITACAO = XLO_ITENSRMSM!soli_cd_codigo
                End If
                XLO_ITENSRMSM.Close
                XGT_SQL = "DELETE ItensSolicitacoes WHERE soli_cd_Codigo = " & Str(XLL_CODSOLICITACAO) & _
                                  " AND mate_cd_Reduzido = " & VFX_ITENS(XGI_INDICE, 6)
                Conexao.Execute XGT_SQL
                XGT_SQL = "SELECT * FROM ItensSolicitacoes WHERE soli_cd_codigo = " & CStr(XLL_CODSOLICITACAO)
                SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Estatico
                If XLO_ITENSRMSM.EOF Then
                    'Apaga ItensRMSolicitacoes
                    XGT_SQL = "DELETE ItensRMSolicitacoes WHERE soli_cd_Codigo = " & Str(XLL_CODSOLICITACAO)
                    Conexao.Execute XGT_SQL
                    'Apaga Solicitacoes
                    XGT_SQL = "DELETE Solicitacoes WHERE soli_cd_Codigo = " & Str(XLL_CODSOLICITACAO)
                    Conexao.Execute XGT_SQL
                End If
                XLO_ITENSRMSM.Close
                Set XLO_ITENSRMSM = Nothing
             End If
            'GRAVA A SAIDA DO MATERIAL
             If CDbl(VFX_ITENS(XGI_INDICE, 3)) - CDbl(VFX_ITENS(XGI_INDICE, 13)) > 0 Then
                 If Not XLB_EXISTESAIDA Then
                     XLB_EXISTESAIDA = True
                    XGT_SQL = "SELECT * FROM ItensRMSaidaMateriais WHERE itrm_cd_codigo = " & CStr(XLL_CODITEM)
                    SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Estatico
                    If XLO_ITENSRMSM.EOF Then
                        'Se está alterando e não existe item, é porque o único que existia foi excluído
                        'Deletar a saida com o código corrente para que a nova saída seja inserida
                        If XInserir = "A" And XFL_CODSAIDA > 0 Then
                            Conexao.Execute "DELETE FROM SaidaMateriais WHERE sama_Nr_Requisicao = '" & XFL_CODSAIDA & "'"
                        End If
                    
                        XFL_CODSAIDA = -1
                    Else
                        XFL_CODSAIDA = XLO_ITENSRMSM!sama_nr_Ordem
                    End If
                    XLO_ITENSRMSM.Close
                     If XFL_CODSAIDA = -1 Then
                    'INCLUSAO
                        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
                        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
                        XLO_SAIDA.AddNew
                    'DADOS DA NOTA
                        XLO_SAIDA!sama_dt_Saida.Value = DtpDTMovimento.Value
                        XLO_SAIDA!cere_cd_PcrOrigem.Value = XFT_CODALMOXARIFADO
                        XLO_SAIDA!cere_cd_PcrDestino.Value = DatCrDestino.Recordset!cere_cd_PCR.Value
                        XLO_SAIDA!sama_nr_Requisicao.Value = FunNulo(Chave)
                        XLO_SAIDA!sama_tx_AplicacaoDireta.Value = "N"
                        XLO_SAIDA!sama_cd_NaturezaDocumento.Value = "4" 'XGT_ESTOQUESAIDA
                    Else
                    'ALTERAÇÃO
                        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA
                        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
                    End If
                    'VALORES
                    XLO_SAIDA!sama_vl_TotalSaida.Value = CDbl(FunNuloVal(LblValorTotal.Caption))
                    XLO_SAIDA!func_cd_operador.Value = func_cd_operador
                    XLO_SAIDA!sama_tx_entregue.Value = "N"
                    XLO_SAIDA!sama_nr_serie.Value = "RM"
                    XLO_SAIDA.Update
                
                    'SELECIONA O NUMERO DA SAIDA PARA ARMAZENA NO NUMERO DA NOTA FISCAL
                    XFL_CODSAIDA = XLO_SAIDA!sama_nr_Ordem.Value
                    XLO_SAIDA.Close
                    Set XLO_SAIDA = Nothing
                    
                    LblNumdoc.Caption = Format(XFL_CODSAIDA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
                    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
                              LblNumdoc.Caption & "' WHERE sama_nr_Ordem= " & XFL_CODSAIDA
                    Conexao.Execute XGT_SQL
                End If
                'Gravar Item de relacionamento
                'Gravação de ItensRMSaidaMateriais
                XGT_SQL = "SELECT * FROM ItensRMSaidaMateriais WHERE itrm_cd_codigo = " & CStr(XLL_CODITEM)
                SubQOpenRecordset XLO_ITENSRMSM, XGT_SQL, Dinamico
                If XLO_ITENSRMSM.EOF Then
                     XLO_ITENSRMSM.AddNew
                     XLO_ITENSRMSM!itrm_cd_codigo.Value = XLL_CODITEM
                     XLO_ITENSRMSM!sama_nr_Ordem.Value = XFL_CODSAIDA
                     XLO_ITENSRMSM!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
                 End If
                 XLO_ITENSRMSM!irsm_nr_Quantidade.Value = CDbl(VFX_ITENS(XGI_INDICE, 3)) - CDbl(VFX_ITENS(XGI_INDICE, 13))
                 XLO_ITENSRMSM.Update
                 
                 XLO_ITENSRMSM.Close
                 Set XLO_ITENSRMSM = Nothing
                 
            End If
        Else
            If XLO_ITSAIDA.RecordCount > 0 Then
            'CASO O MATERIAL TENHA SIDO EXCLUIDO DA LISTA DE SAIDA VERIFICA SE EXISTE _
             CONSIGNAÇÃO
                XGT_SQL = "SELECT * FROM ItensSaida WHERE " & _
                            "sama_nr_Ordem=" & Str(XFL_NUMORDEM) & " AND " & _
                            "mate_cd_reduzido=" & Str(XLO_ITSAIDA!mate_cd_Reduzido.Value) & " AND " & _
                            "itsa_cd_naturezaitem= 'C'"
                SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                XLL_CODITEMSAIDA = -1
                If Not XLO_CONSITSA.EOF Then
                    XLL_CODITEMSAIDA = XLO_CONSITSA!itsa_cd_Codigo
                End If
                XLO_CONSITSA.Close
                Set XLO_CONSITSA = Nothing
                If XLL_CODITEMSAIDA <> -1 Then
                    XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE " & _
                                "sama_nr_Ordem=" & Str(XFL_NUMORDEM) & " AND " & _
                                "mate_cd_reduzido=" & Str(XLO_ITSAIDA!mate_cd_Reduzido.Value) & " AND " & _
                                "itsa_cd_Codigo=" & Str(XLL_CODITEMSAIDA)
                    SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                    If Not XLO_CONSITSA.EOF Then
                        XLO_CONSITSA.MoveFirst
                        'REFAZ SALDO DE CONSIGNACAO
                        Do While Not XLO_CONSITSA.EOF
                            XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                            "cons_vl_QuantSaida - " & XLO_CONSITSA!cons_vl_QuantUtilizada.Value & _
                            " WHERE cons_nr_Ordem=" & XLO_CONSITSA!cons_nr_Ordem.Value
                            Conexao.Execute XGT_SQL
                            XLO_CONSITSA.MoveNext
                        Loop
                        XLO_CONSITSA.Close
                        Set XLO_CONSITSA = Nothing
                        'APAGA RELACAO CONSIGNACAO ITEM SAIDA
                        XGT_SQL = "DELETE FROM ConsignacaoItemSaida WHERE " & _
                                    "sama_nr_Ordem=" & Str(XFL_NUMORDEM) & " AND " & _
                                    "mate_cd_reduzido=" & Str(XLO_ITSAIDA!mate_cd_Reduzido.Value) & " AND " & _
                                    "itsa_cd_Codigo=" & Str(XLL_CODITEMSAIDA)
                        Conexao.Execute XGT_SQL
                    Else
                        XLO_CONSITSA.Close
                        Set XLO_CONSITSA = Nothing
                    End If
                End If
                'APAGA ITENS RELACIONADOS A saida
                XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & Str(XFL_NUMORDEM) & " AND mate_cd_reduzido = " & Str(XLO_ITSAIDA!mate_cd_Reduzido.Value)
                Conexao.Execute XGT_SQL
                'APAGA ITENS relacionados a solicitações
                XGT_SQL = "SELECT * FROM ItensRMSolicitacoes WHERE itrm_cd_codigo = " & XLO_ITSAIDA!itrm_cd_codigo
                SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                If Not XLO_CONSITSA.EOF Then
                    XGT_SQL = "DELETE FROM ItensSolicitacoes WHERE soli_cd_codigo =" & Str(XLO_CONSITSA!soli_cd_codigo) & " AND mate_cd_reduzido = " & Str(XLO_CONSITSA!mate_cd_Reduzido)
                    Conexao.Execute XGT_SQL
                End If
                XLO_CONSITSA.Close
                Set XLO_CONSITSA = Nothing
                
                'APAGA tabelas de relacionamentos de itens com Solicitações e Consumos
                XGT_SQL = "DELETE FROM ItensRMSaidaMateriais WHERE itrm_cd_codigo =" & XLO_ITSAIDA!itrm_cd_codigo
                Conexao.Execute XGT_SQL
                XGT_SQL = "DELETE FROM ItensRMSolicitacoes WHERE itrm_cd_codigo =" & XLO_ITSAIDA!itrm_cd_codigo
                Conexao.Execute XGT_SQL
                
                XLO_ITSAIDA.Delete
                XLO_ITSAIDA.Update
            End If
        End If
    Next
    XLO_ITSAIDA.Close
    Set XLO_ITSAIDA = Nothing

'-------- IGUAL À ROTINA DE GRAVAÇÃO DE CONSUMO --------------
'GRAVA ITENS de SAÍDA DE MATERIAIS
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
              XFL_CODSAIDA
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Dinamico
    'SELEÇÃO DOS ITEMS
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        For XLI_INDNATU = 0 To 2
            'SELEÇÃO DA NATUREZA DO ITEM
            Select Case XLI_INDNATU
                Case 0
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='N'"
                    XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "N"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 10)
                Case 1
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='D'"
                    XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "D"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 11)
                Case 2
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='C'"
                    XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "C"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 12)
            End Select
            
            'VERIFICA SE ITEM FOI EXCLUIDO
            If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                If XLF_QTDNATUREZA > 0 Then
                    If XLO_ITSAIDA.RecordCount = 0 Then
                        XLO_ITSAIDA.AddNew
                        XLO_ITSAIDA!sama_nr_Ordem.Value = XFL_CODSAIDA
                        XLO_ITSAIDA!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
                        XLO_ITSAIDA!itsa_cd_NaturezaItem.Value = XLT_NATITEM
                        XLO_ITSAIDA!itsa_cd_Movestoque = FunPegaGuardaUltimo("E")
                    Else
                        XLL_CODITEM = XLO_ITSAIDA!itsa_cd_Codigo.Value
                    End If
                    XLO_ITSAIDA!unfo_cd_UnidadeFornecimento.Value = VFX_ITENS(XGI_INDICE, 2)
                    valorXLF_QTDNATUREZA = funTransfVirgPontoDouble(XLF_QTDNATUREZA) 'Linha adicionada em 13/05/08 - Patrícia
                    XLO_ITSAIDA!itsa_vl_QuantSaida.Value = valorXLF_QTDNATUREZA 'Linha alterada em 13/05/08 - Patrícia
                    XLO_ITSAIDA!itsa_vl_Unitario.Value = CDbl(VFX_ITENS(XGI_INDICE, 4))
                    XLO_ITSAIDA!itsa_vl_CustoIndexador.Value = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
                                VFX_ITENS(XGI_INDICE, 6), 6, DtpDTMovimento.Value)
                    XLO_ITSAIDA!itsa_dt_Movimento.Value = DtpDTMovimento.Value
                    XLO_ITSAIDA.Update
                Else
                    If XLO_ITSAIDA.RecordCount <> 0 Then
                    'CASO O MATERIAL TENHA SIDO EXCLUIDO DA LISTA DE SAIDA VERIFICA SE EXISTE _
                     CONSIGNAÇÃO
                        XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                                  XLO_ITSAIDA!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                                  XLO_ITSAIDA!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                                  XLO_ITSAIDA!itsa_cd_Codigo.Value
                        SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                        If Not XLO_CONSITSA.EOF Then
                            XLO_CONSITSA.MoveFirst
                            'REFAZ SALDO DE CONSIGNACAO
                            Do While Not XLO_CONSITSA.EOF
                                XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                                "cons_vl_QuantSaida - " & XLO_CONSITSA!cons_vl_QuantUtilizada.Value & _
                                " WHERE cons_nr_Ordem=" & XLO_CONSITSA!cons_nr_Ordem.Value
                                Conexao.Execute XGT_SQL
                                XLO_CONSITSA.MoveNext
                            Loop
                            XLO_CONSITSA.Close

                            'APAGA RELACAO CONSIGNACAO ITEM SAIDA
                            XGT_SQL = "DELETE FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                                  XLO_ITSAIDA!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                                  XLO_ITSAIDA!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                                  XLO_ITSAIDA!itsa_cd_Codigo.Value
                            Conexao.Execute XGT_SQL
                        Else
                            XLO_CONSITSA.Close
                        End If
                        XLO_ITSAIDA.Delete
                        XLO_ITSAIDA.Update
                    End If
                End If
            Else
                If XLO_ITSAIDA.RecordCount <> 0 Then
                'CASO O MATERIAL TENHA SIDO EXCLUIDO DA LISTA DE SAIDA VERIFICA SE EXISTE _
                 CONSIGNAÇÃO
                    XGT_SQL = "SELECT * FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                              XLO_ITSAIDA!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                              XLO_ITSAIDA!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                              XLO_ITSAIDA!itsa_cd_Codigo.Value
                    SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico
                    If Not XLO_CONSITSA.EOF Then
                        XLO_CONSITSA.MoveFirst
                        'REFAZ SALDO DE CONSIGNACAO
                        Do While Not XLO_CONSITSA.EOF
                            XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                            "cons_vl_QuantSaida - " & XLO_CONSITSA!cons_vl_QuantUtilizada.Value & _
                            " WHERE cons_nr_Ordem=" & XLO_CONSITSA!cons_nr_Ordem.Value
                            Conexao.Execute XGT_SQL
                            XLO_CONSITSA.MoveNext
                        Loop
                        XLO_CONSITSA.Close
                        'APAGA RELACAO CONSIGNACAO ITEM SAIDA
                        XGT_SQL = "DELETE FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                              XLO_ITSAIDA!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                              XLO_ITSAIDA!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                              XLO_ITSAIDA!itsa_cd_Codigo.Value
                        Conexao.Execute XGT_SQL
                    Else
                        XLO_CONSITSA.Close
                    End If
                    XLO_ITSAIDA.Delete
                    XLO_ITSAIDA.Update
                End If
            End If
        Next
    Next
    XLO_ITSAIDA.Close
    Set XLO_ITSAIDA = Nothing

''07/2006 O trecho de código abaixo foi transferido para o começo do código, pois
''neste momento, os itens já foram excluidos da tabela de ItensSaida, mas precisamos calcular
''o saldo de todos os itens, principalmente do excluidos.
''ARMAZENA OS ITENS NA ARRAY, CASO SEJA EFETUADO O CALCULO RETROATIVO
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XFL_CODSAIDA
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Estatico
'    VLX_ITENS.ReDim 0, XLO_ITSAIDA.RecordCount - 1, 0, 14
'    XGI_INDICE = -1
'    Do While Not XLO_ITSAIDA.EOF
'        XGI_INDICE = XGI_INDICE + 1
'        XLL_CODITEM = XLO_ITSAIDA!mate_cd_Reduzido.Value
'        XLT_NATITEM = XLO_ITSAIDA!itsa_cd_NaturezaItem.Value
'        VLX_ITENS(XGI_INDICE, 9) = XLL_CODITEM
'        VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
'        XLO_ITSAIDA.MoveNext
'    Loop

'ATUALIZA SAIDA DE MATERIAIS CONSIGNADOS
    If XLO_ITSAIDA.RecordCount > 0 Then
        'XGT_SQL = "SELECT * FROM consignacoes ORDER BY cons_vl_VlEntrada"
        XGT_SQL = "SELECT * FROM consignacoes ORDER BY cons_dt_remessa"
        SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico

        XGT_SQL = "SELECT * FROM ConsignacaoItemSaida ORDER BY cons_vl_QuantUtilizada DESC"
        SubQOpenRecordset XLO_CONSITSA, XGT_SQL, Estatico

        XLO_ITSAIDA.MoveFirst
        Do While Not XLO_ITSAIDA.EOF
            If XLO_ITSAIDA!itsa_cd_NaturezaItem.Value = "C" Then
            'CONVERTE QUANT PARA UNIDADE CONTROLE
                XLF_SAIDA = FunConverteUnContrPadrao(XLO_ITSAIDA!mate_cd_Reduzido.Value, _
                    XLO_ITSAIDA!unfo_cd_UnidadeFornecimento.Value, _
                    XLO_ITSAIDA!itsa_vl_QuantSaida.Value)
            'VERIFICA QUAIS CONSIGNACOES E TOTAIS FORAM UTILIZADOS
                XLO_CONSITSA.Close
                XLO_CONSITSA.Open
                XLO_CONSITSA.Filter = "sama_nr_Ordem=" & XLO_ITSAIDA!sama_nr_Ordem.Value & _
                                     " AND mate_cd_reduzido=" & XLO_ITSAIDA!mate_cd_Reduzido.Value & _
                                     " AND itsa_cd_Codigo=" & XLO_ITSAIDA!itsa_cd_Codigo.Value
                
                XLO_CONSIGNACAO.Filter = "mate_cd_Reduzido=" & XLO_ITSAIDA!mate_cd_Reduzido.Value & _
                " AND cons_bl_Concluido <>'S'"
                'LIMPA VETOR
                VLX_LTCONSIGNACAO.ReDim 0, 0, 0, 7
                VLX_LTCONSIGNACAO.Clear
                'MONTA LISTA DE CONSIGNACOES APTAS A SEREM UTLIZADAS
                Do While Not XLO_CONSIGNACAO.EOF
                    If VLX_LTCONSIGNACAO(0, 0) = Empty Then
                        XLI_INDICE = 0
                    Else
                        VLX_LTCONSIGNACAO.Insert 1, VLX_LTCONSIGNACAO.UpperBound(1) + 1
                        XLI_INDICE = VLX_LTCONSIGNACAO.UpperBound(1)
                    End If
                    VLX_LTCONSIGNACAO(XLI_INDICE, 0) = XLO_CONSIGNACAO!cons_nr_Ordem.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 1) = XLO_CONSIGNACAO!mate_cd_Reduzido.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 2) = XLO_CONSIGNACAO!focl_cd_forncli.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 3) = XLO_CONSIGNACAO!iten_cd_Codigo.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 4) = XLO_CONSIGNACAO!enma_nr_Ordem.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 5) = XLO_CONSIGNACAO!cons_vl_QuantEntrada.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 6) = XLO_CONSIGNACAO!cons_vl_QuantSaida.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 7) = XLO_CONSIGNACAO!cons_vl_QuantEntrada.Value - _
                            XLO_CONSIGNACAO!cons_vl_QuantSaida.Value
                    XLO_CONSIGNACAO.MoveNext
                Loop
                XLO_CONSIGNACAO.Close
                Set XLO_CONSIGNACAO = Nothing
                
                If XLO_CONSITSA.EOF Then
                    'NAO FOI UTILIZADA NENHUMA
                    'VERIFICA QUANTAS CONSIGNAÇOES SERAM UTLIZADAS
                    XLI_NCONSG = -1
                    XLF_SLCONSIGNADO = 0
                    For XLI_INDICE = 0 To VLX_LTCONSIGNACAO.UpperBound(1)
                        XLF_SLCONSIGNADO = XLF_SLCONSIGNADO + VLX_LTCONSIGNACAO(XLI_INDICE, 7)
                        If XLF_SLCONSIGNADO > 0 Then
                            XLI_NCONSG = XLI_INDICE
                            If XLF_SLCONSIGNADO >= XLF_SAIDA Then
                                Exit For
                            End If
                        End If
                    Next

                Else
                'FOI UTILIZADA UMA OU MAIS CONSIGNACOES
                    'RESTABELECE O SALDO DE CADA CONSIGNAÇÃO UTLIZADA
                    For XLI_INDICE = 0 To VLX_LTCONSIGNACAO.UpperBound(1)
                        XLO_CONSITSA.Close
                        XLO_CONSITSA.Open
                        XLO_CONSITSA.Filter = "sama_nr_Ordem=" & XLO_ITSAIDA!sama_nr_Ordem & _
                            " AND mate_cd_reduzido=" & XLO_ITSAIDA!mate_cd_Reduzido & _
                            " AND itsa_cd_Codigo=" & XLO_ITSAIDA!itsa_cd_Codigo & _
                            " AND cons_nr_Ordem=" & VLX_LTCONSIGNACAO(XLI_INDICE, 0)
                        If Not XLO_CONSITSA.EOF Then
                            VLX_LTCONSIGNACAO(XLI_INDICE, 6) = VLX_LTCONSIGNACAO(XLI_INDICE, 6) - _
                                XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                            VLX_LTCONSIGNACAO(XLI_INDICE, 7) = VLX_LTCONSIGNACAO(XLI_INDICE, 7) + _
                                XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                            XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                                VLX_LTCONSIGNACAO(XLI_INDICE, 6) & _
                                " WHERE mate_cd_Reduzido = " & VLX_LTCONSIGNACAO(XLI_INDICE, 1) & _
                                " AND focl_cd_FornCli=" & VLX_LTCONSIGNACAO(XLI_INDICE, 2) & _
                                " AND iten_cd_Codigo=" & VLX_LTCONSIGNACAO(XLI_INDICE, 3) & _
                                " AND enma_nr_Ordem=" & VLX_LTCONSIGNACAO(XLI_INDICE, 4)
                            Conexao.Execute XGT_SQL
                        End If
                    Next
                    'VERIFICA QUANTAS CONSIGNAÇOES SERAM UTLIZADAS
                    XLI_NCONSG = -1
                    For XLI_INDICE = 0 To VLX_LTCONSIGNACAO.UpperBound(1)
                        XLF_SLCONSIGNADO = XLF_SLCONSIGNADO + VLX_LTCONSIGNACAO(XLI_INDICE, 7)
                        XLI_NCONSG = XLI_INDICE
                        If XLF_SLCONSIGNADO >= XLF_SAIDA Then
                            Exit For
                        End If
                    Next
                    'LIMPA A TABELA DE CONSIGNACOES UTLIZADAS
                    XGT_SQL = "DELETE FROM ConsignacaoItemSaida WHERE sama_nr_Ordem=" & _
                              XLO_ITSAIDA!sama_nr_Ordem.Value & " AND mate_cd_reduzido=" & _
                              XLO_ITSAIDA!mate_cd_Reduzido.Value & " AND itsa_cd_Codigo=" & _
                              XLO_ITSAIDA!itsa_cd_Codigo.Value
                    Conexao.Execute XGT_SQL
                End If
                'GRAVA CONSIGNACOES
                For XLI_INDICE = 0 To XLI_NCONSG
                    XLF_SLCONSIGNADO = VLX_LTCONSIGNACAO(XLI_INDICE, 7)
                    If XLF_SLCONSIGNADO > 0 Then
                        If XLF_SAIDA <= XLF_SLCONSIGNADO Then
                            XLF_NOVASAIDA = XLF_SAIDA
                            XLF_SAIDA = 0
                        Else
                            XLF_NOVASAIDA = XLF_SLCONSIGNADO
                            XLF_SAIDA = XLF_SAIDA - XLF_NOVASAIDA
                        End If
                        XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = cons_vl_QuantSaida + " & _
                            XLF_NOVASAIDA & " WHERE mate_cd_Reduzido = " & _
                            VLX_LTCONSIGNACAO(XLI_INDICE, 1) & " AND focl_cd_FornCli=" & _
                            VLX_LTCONSIGNACAO(XLI_INDICE, 2) & " AND iten_cd_Codigo=" & _
                            VLX_LTCONSIGNACAO(XLI_INDICE, 3) & " AND enma_nr_Ordem=" & _
                            VLX_LTCONSIGNACAO(XLI_INDICE, 4)
                        Conexao.Execute XGT_SQL
                        XGT_SQL = "INSERT ConsignacaoItemSaida (cons_nr_Ordem, sama_nr_Ordem, " & _
                                  "mate_cd_Reduzido, itsa_cd_Codigo, cons_vl_QuantUtilizada) " & _
                                  "VALUES (" & VLX_LTCONSIGNACAO(XLI_INDICE, 0) & ", " & _
                                  XLO_ITSAIDA!sama_nr_Ordem.Value & ", " & _
                                  XLO_ITSAIDA!mate_cd_Reduzido.Value & ", " & _
                                  XLO_ITSAIDA!itsa_cd_Codigo.Value & ", " & _
                                  FunTrataFloat(XLF_NOVASAIDA) & ")"
                        Conexao.Execute XGT_SQL
                    End If
                Next
            End If
            XLO_ITSAIDA.MoveNext
        Loop
    End If
    XLO_ITSAIDA.Close
    Set XLO_ITSAIDA = Nothing
'-------------------------------------------------------------
    
    'Fechando a transação para liberar as tabelas de contabilidade e financeiro
    'Se houver erro na rotina de custo médio os valores deverão ser recalculados através
    'da alteração e regravação deste documento para que a rotina seja chamada novamente
    'para efetuar os cálculos
    '04/2006 - Não é possível manter este código fora da transação. Risco de inconsistência nos saldos e custo médio
    'Conexao.CommitTrans
    'Conexao.BeginTrans
    'ATUALIZA SALDO DO MATERIAL E CUSTO MEDIO
    If XInserir = "I" Then
        If DtpDTMovimento.Value = XFD_ULTIMASAIDA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
            SubInclusaoSalCMSaida XFL_CODSAIDA, XFT_CODALMOXARIFADO
        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
            SubSaldoCMTotal VLX_ITENS, False, DtpDTMovimento.Value
        End If
    Else
        SubSaldoCMTotal VLX_ITENS, False, DtpDTMovimento.Value
    End If
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault
    Unload Formulario
    Exit Sub

TrataErro:
    Conexao.RollbackTrans
    
    funTrataErros (ComMensagem)
    Screen.MousePointer = vbDefault
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmRM
    Formulario.Top = 1000
    Formulario.Left = 0
    If MskCrDestino.Enabled Then
        MskCrDestino.SetFocus
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
'VARIAVEIS
    Dim XLO_SALDO As adodb.Recordset
    Dim XLF_SALDON As Double, XLF_SALDOD As Double, XLF_SALDOC As Double
    
    funChecarCampos = True

'CHECA CAMPOS OBRIGATORIOS
    If FunObrigatorioCBO(CboCrDestino, "O Centro de Custo Destino é Obrigatório") Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 7) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If

'VERIFICA DATA DO MOVIMENTO
    If DtpDTMovimento.Value < Date And XInserir = "I" Then
        MsgBox "A data da Requisição de Material não pode ser inferior a data Corrente", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If

'verifica se existe cotação do indexador para a data
'    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function

'CHECA SALDO DO MATERIAL
'    If DtpDTMovimento.Value < Date Then
'        XGT_SQL = "SELECT * FROM ConsESTSaldoData WHERE cere_cd_Pcr='" & _
'        XFT_CODALMOXARIFADO & "' ORDER BY  Movimento"
'        SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
'        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
'            If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
'                XGT_SQL = "mate_cd_reduzido=" & VFX_ITENS(XGI_INDICE, 6)
'                If XInserir <> "I" Then
'                    XGT_SQL = XGT_SQL & " AND Codmovimento<>" & XFL_CODSAIDA
'                End If
'                XLO_SALDO.Filter = XGT_SQL
'                If XLO_SALDO.EOF Then
'                    MsgBox "O Material abaixo não possui saldo suficiente para esta Saída" & _
'                    Chr(10) & "Código...: " & VFX_ITENS(XGI_INDICE, 0) & _
'                    Chr(10) & "Descrição: " & VFX_ITENS(XGI_INDICE, 1) & "" _
'                    , vbCritical, "ATENÇÃO"
'                    Exit Function
'                Else
'                    XLO_SALDO.MoveFirst
'
'                    Do While Not XLO_SALDO.EOF
'                        If XLO_SALDO!Tipo.Value = "E" Then
'                            Select Case XLO_SALDO!NATUREZA.Value
'                                Case "N"
'                                    XLF_SALDON = XLF_SALDON + _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                                Case "D"
'                                    XLF_SALDOD = XLF_SALDOD + _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                                Case "C"
'                                    XLF_SALDOC = XLF_SALDOC + _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                            End Select
'                        Else
'                            Select Case XLO_SALDO!NATUREZA.Value
'                                Case "N"
'                                    XLF_SALDON = XLF_SALDON - _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                                Case "D"
'                                    XLF_SALDOD = XLF_SALDOD - _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                                Case "C"
'                                    XLF_SALDOC = XLF_SALDOC - _
'                                                FunConverteUnContrPadrao(XLO_SALDO!mate_cd_Reduzido.Value, _
'                                                XLO_SALDO!Unidade.Value, XLO_SALDO!Quantidade.Value)
'                            End Select
'                        End If
'                        XLO_SALDO.MoveNext
'                    Loop
'                    XLF_SALDON = XLF_SALDON - FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 6), _
'                                VFX_ITENS(XGI_INDICE, 2), VFX_ITENS(XGI_INDICE, 10))
'                    XLF_SALDOD = XLF_SALDOD - FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 6), _
'                                VFX_ITENS(XGI_INDICE, 2), VFX_ITENS(XGI_INDICE, 11))
'                    XLF_SALDOC = XLF_SALDOC - FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 6), _
'                                VFX_ITENS(XGI_INDICE, 2), VFX_ITENS(XGI_INDICE, 12))
'                    If XLF_SALDON < 0 Or XLF_SALDOD < 0 Or XLF_SALDOC < 0 Then
'                        MsgBox "O Material abaixo vai Gerar um Saldo Negativo, em virtude de " & _
'                        "já existir Saídas posteriores a este Movimento" & _
'                        Chr(10) & "Código...: " & VFX_ITENS(XGI_INDICE, 0) & _
'                        Chr(10) & "Descrição: " & VFX_ITENS(XGI_INDICE, 1) & "" _
'                        , vbCritical, "ATENÇÃO"
'                        Exit Function
'                    End If
'                End If
'            End If
'        Next
'    End If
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
        MskCrDestino.PromptInclude = True
        
        Dim XLO_EXISTE As Object
        XGT_SQL = "SELECT * FROM CentroResultados " & _
                   "WHERE cere_cd_estruturado ='" & MskCrDestino.Text & "' AND " & _
                         "empr_cd_empresa = " & PCodEmpresa
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        If Not XLO_EXISTE.EOF Then
            CboCrDestino.BoundText = XLO_EXISTE!cere_cd_PCR
        Else
            MsgBox "Não existe Centro de Custo com este código estruturado.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCrDestino.SetFocus
        End If
        XLO_EXISTE.Close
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
    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
        TxtVlQuantidade.Text = 0
    Else
        If IsNumeric(TxtVlQuantidade.Text) Then
            TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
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
    LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 0)
End Sub
