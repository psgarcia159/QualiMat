VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTransferencia 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Manutenção de Transferência"
   ClientHeight    =   5295
   ClientLeft      =   1695
   ClientTop       =   2685
   ClientWidth     =   9495
   Icon            =   "FrmTransferencia.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5295
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel PanCadItem 
      Height          =   1965
      Left            =   540
      TabIndex        =   24
      Top             =   2340
      Visible         =   0   'False
      Width           =   7035
      _Version        =   65536
      _ExtentX        =   12409
      _ExtentY        =   3466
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
         TabIndex        =   27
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
         Left            =   4440
         TabIndex        =   26
         Top             =   1500
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   5280
         TabIndex        =   25
         Text            =   "TxtVlQuantidadeItem"
         Top             =   720
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   28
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
            Bindings        =   "FrmTransferencia.frx":000C
            Height          =   330
            Left            =   1920
            TabIndex        =   29
            Top             =   120
            Width           =   4380
            _ExtentX        =   7726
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
            TabIndex        =   30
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
            TabIndex        =   31
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmTransferencia.frx":0027
            Picture         =   "FrmTransferencia.frx":0479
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
            TabIndex        =   44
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
            TabIndex        =   43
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
            TabIndex        =   42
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
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   39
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
            TabIndex        =   38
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
            TabIndex        =   37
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
            TabIndex        =   36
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
            TabIndex        =   35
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
            TabIndex        =   34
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
            TabIndex        =   33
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
            TabIndex        =   32
            Top             =   165
            Width           =   765
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmTransferencia.frx":058B
         Height          =   330
         Left            =   1920
         TabIndex        =   45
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
         Left            =   5280
         TabIndex        =   51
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
         TabIndex        =   50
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
         TabIndex        =   49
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
         TabIndex        =   48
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
         TabIndex        =   47
         Top             =   1148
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
         Left            =   4170
         TabIndex        =   46
         Top             =   788
         Width           =   1050
      End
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
      Left            =   2805
      TabIndex        =   12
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
      TabIndex        =   13
      Top             =   4920
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatCr 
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
      Caption         =   "DatCr"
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
   Begin Threed.SSFrame fraDevolucao 
      Height          =   4815
      Left            =   120
      TabIndex        =   14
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
         TabIndex        =   5
         Text            =   "TxtNRequisicao"
         Top             =   1290
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   5340
         TabIndex        =   6
         Top             =   1290
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   65863681
         CurrentDate     =   37410
      End
      Begin Threed.SSFrame FraItens 
         Height          =   3030
         Left            =   120
         TabIndex        =   21
         Top             =   1665
         Width           =   9015
         _Version        =   65536
         _ExtentX        =   15901
         _ExtentY        =   5345
         _StockProps     =   14
         Caption         =   " Itens Transferidos"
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
            Left            =   7680
            TabIndex        =   10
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
            TabIndex        =   11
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
            TabIndex        =   9
            Top             =   240
            Width           =   1245
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   2685
            Left            =   120
            TabIndex        =   8
            Top             =   255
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
            Columns(4).NumberFormat=   "###,##0.#000"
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
            Columns(10).Caption=   "QtdNormal"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "QtdDoado"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "QtdConsignado"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   13
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=13"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=5953"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=5874"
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
            Splits(0)._ColumnProps(28)=   "Column(3).Width=2037"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1958"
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
            _StyleDefs(85)  =   "Named:id=33:Normal"
            _StyleDefs(86)  =   ":id=33,.parent=0"
            _StyleDefs(87)  =   "Named:id=34:Heading"
            _StyleDefs(88)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(89)  =   ":id=34,.wraptext=-1"
            _StyleDefs(90)  =   "Named:id=35:Footing"
            _StyleDefs(91)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(92)  =   "Named:id=36:Selected"
            _StyleDefs(93)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(94)  =   "Named:id=37:Caption"
            _StyleDefs(95)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(96)  =   "Named:id=38:HighlightRow"
            _StyleDefs(97)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(98)  =   "Named:id=39:EvenRow"
            _StyleDefs(99)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(100) =   "Named:id=40:OddRow"
            _StyleDefs(101) =   ":id=40,.parent=33"
            _StyleDefs(102) =   "Named:id=41:RecordSelector"
            _StyleDefs(103) =   ":id=41,.parent=34"
            _StyleDefs(104) =   "Named:id=42:FilterBar"
            _StyleDefs(105) =   ":id=42,.parent=33"
         End
      End
      Begin MSDataListLib.DataCombo CboCr 
         Bindings        =   "FrmTransferencia.frx":05B0
         Height          =   315
         Left            =   3120
         TabIndex        =   2
         Top             =   555
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_Estruturado"
         Text            =   "CboCrOrigem"
      End
      Begin MSMask.MaskEdBox MskCr 
         Height          =   315
         Left            =   1800
         TabIndex        =   1
         Top             =   555
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimpaCr 
         Height          =   315
         Left            =   8640
         TabIndex        =   17
         Top             =   555
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmTransferencia.frx":05C4
         Picture         =   "FrmTransferencia.frx":0A16
      End
      Begin MSDataListLib.DataCombo CboCRDestino 
         Bindings        =   "FrmTransferencia.frx":0B28
         Height          =   315
         Left            =   3120
         TabIndex        =   4
         Top             =   930
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_Estruturado"
         Text            =   "CboCRDestino"
      End
      Begin MSMask.MaskEdBox MskCRDestino 
         Height          =   315
         Left            =   1800
         TabIndex        =   3
         Top             =   915
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin Threed.SSCommand CmdLimpaCrDestino 
         Height          =   315
         Left            =   8640
         TabIndex        =   22
         Top             =   930
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmTransferencia.frx":0B43
         Picture         =   "FrmTransferencia.frx":0F95
      End
      Begin VB.Label LblCCDestino 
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
         Left            =   585
         TabIndex        =   23
         Top             =   975
         Width           =   1140
      End
      Begin VB.Label LblCr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         TabIndex        =   16
         Top             =   615
         Width           =   1080
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   7785
         TabIndex        =   7
         Top             =   1290
         Width           =   1200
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
         Left            =   6705
         TabIndex        =   20
         Top             =   1350
         Width           =   1005
      End
      Begin VB.Label LblDtTransferencia 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data da Transferência:"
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
         Left            =   3300
         TabIndex        =   19
         Top             =   1365
         Width           =   1980
      End
      Begin VB.Label LblRequisicao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Left            =   150
         TabIndex        =   18
         Top             =   1350
         Width           =   1560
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
         TabIndex        =   15
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label LblNumDoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblNumDoc"
         Height          =   315
         Left            =   1800
         TabIndex        =   0
         Top             =   180
         Width           =   1200
      End
   End
   Begin MSAdodcLib.Adodc DatCRDEstino 
      Height          =   330
      Left            =   240
      Top             =   5895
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
      Caption         =   "DatCRDEstino"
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
Attribute VB_Name = "FrmTransferencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'VARIAVEIS DO FORMULARIO
Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Public XFT_TIPOTRANSF        As String       'TIPO DO REGISTRO DE TRANSFERENCIA (ENTRADA, SAIDA OU OS DOIS)
Dim XFL_CODSAIDA            As Long         'ARMAZENA O CODIGO DA SAIDA
Dim XFL_CODITEMSAIDA        As Long         'ARMAZENA CODIGO DO ITEM DE SAIDA
Dim XFL_CODENTRADA          As Long         'ARMAZENA O CODIGO DE ENTRADA
Dim XFL_CODITEMENTRADA      As Long         'ARMAZENA CODIGO DO ITEM DE ENTRADA
Dim VFX_ITENS               As New XArray   'ARMAZENA OS ITENS
Dim XFT_ITENSMATERIAIS      As String       'ARMAZENA TIPO DE MOVIMENTO - I- INCLUSÃO, A- ALTERACAO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFD_DATAORIGINAL        As Date         'ARMAZENA A DATA ORIGINAL, NO CASO DE ALTERAÇÃO DE UMA TRANSFERÊNCIA - PARA VERIFICAÇÃO DE SALDO
Dim XFF_MENORNORMAL         As Double       'armazenar o menor saldo NORMAL do material da data do movimento até a atual
Dim XFF_MENORDOADO          As Double       'armazenar o menor saldo DOADO do material da data do movimento até a atual
Dim XFF_MENORCONSIGNADO     As Double       'armazenar o menor saldo CONSIGNADO do material da data do movimento até a atual
Dim XFD_DATENTRADA          As Date             'DATA DA ENTRADA
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro
Sub subAjustaPorTransferencia()
    Dim XLL_ALTURA As Long

    If XInserir = "I" Then
        XLL_ALTURA = 375
        LblNDocumento.Visible = False
        LblNumDoc.Visible = False
    Else
        XLL_ALTURA = 0
        LblNDocumento.Visible = True
        LblNumDoc.Visible = True
    End If

    If XFT_TIPOTRANSF = "E" Then
        LblCCDestino.Visible = False
        MskCRDestino.Visible = False
        CboCRDestino.Visible = False
        CmdLimpaCrDestino.Visible = False
        LblCr.Top = 615 - XLL_ALTURA
        MskCr.Top = 555 - XLL_ALTURA
        CboCr.Top = 555 - XLL_ALTURA
        CmdLimpaCr.Top = 555 - XLL_ALTURA
        LblRequisicao.Top = 975 - XLL_ALTURA
        TxtNRequisicao.Top = 915 - XLL_ALTURA
        LblDtTransferencia.Top = 975 - XLL_ALTURA
        DtpDTMovimento.Top = 915 - XLL_ALTURA
        LblVlTotal.Top = 975 - XLL_ALTURA
        LblValorTotal.Top = 975 - XLL_ALTURA
        FraItens.Top = 1320 - XLL_ALTURA
        FraItens.Height = 3375 + XLL_ALTURA
        TDBGrid1.Height = 3045 + XLL_ALTURA
    ElseIf XFT_TIPOTRANSF = "S" Then
        LblCr.Visible = False
        MskCr.Visible = False
        CboCr.Visible = False
        CmdLimpaCr.Visible = False
        LblCCDestino.Top = 615 - XLL_ALTURA
        MskCRDestino.Top = 555 - XLL_ALTURA
        CboCRDestino.Top = 555 - XLL_ALTURA
        CmdLimpaCrDestino.Top = 555 - XLL_ALTURA
        LblRequisicao.Top = 975 - XLL_ALTURA
        TxtNRequisicao.Top = 915 - XLL_ALTURA
        LblDtTransferencia.Top = 975 - XLL_ALTURA
        DtpDTMovimento.Top = 915 - XLL_ALTURA
        LblVlTotal.Top = 975 - XLL_ALTURA
        LblValorTotal.Top = 975 - XLL_ALTURA
        FraItens.Top = 1320 - XLL_ALTURA
        FraItens.Height = 3375 + XLL_ALTURA
        TDBGrid1.Height = 3045 + XLL_ALTURA
    Else
        LblCr.Top = 615 - XLL_ALTURA
        MskCr.Top = 555 - XLL_ALTURA
        CboCr.Top = 555 - XLL_ALTURA
        CmdLimpaCr.Top = 555 - XLL_ALTURA
        LblCCDestino.Top = 975 - XLL_ALTURA
        MskCRDestino.Top = 915 - XLL_ALTURA
        CboCRDestino.Top = 915 - XLL_ALTURA
        CmdLimpaCrDestino.Top = 915 - XLL_ALTURA
        LblRequisicao.Top = 1350 - XLL_ALTURA
        TxtNRequisicao.Top = 1290 - XLL_ALTURA
        LblDtTransferencia.Top = 1350 - XLL_ALTURA
        DtpDTMovimento.Top = 1290 - XLL_ALTURA
        LblVlTotal.Top = 1350 - XLL_ALTURA
        LblValorTotal.Top = 1290 - XLL_ALTURA
        FraItens.Top = FraItens.Top - XLL_ALTURA
        FraItens.Height = FraItens.Height + XLL_ALTURA
        TDBGrid1.Height = TDBGrid1.Height + XLL_ALTURA
    End If
End Sub

Sub subPreparaPainel()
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

'SELECIONA ALMOXARIFADO Origem
Private Sub CboCr_Change()
    If CboCr.Text <> "" Then
        DatCr.Recordset.bookmark = CboCr.SelectedItem
        MskCr.Mask = ""
        MskCr.Text = DatCr.Recordset!cere_cd_estruturado.Value
        MskCr.Mask = pPCRmascara
    Else
        MskCr.Mask = ""
        MskCr.Text = ""
        MskCr.Mask = pPCRmascara
    End If
End Sub

Private Sub CboCrDestino_Change()
    If CboCRDestino.Text <> "" Then
        DatCRDEstino.Recordset.bookmark = CboCRDestino.SelectedItem
        MskCRDestino.Mask = ""
        MskCRDestino.Text = DatCRDEstino.Recordset!cere_cd_estruturado.Value
        MskCRDestino.Mask = pPCRmascara
    Else
        MskCRDestino.Mask = ""
        MskCRDestino.Text = ""
        MskCRDestino.Mask = pPCRmascara
    End If
End Sub

'SELECIONA MATERIAL
Private Sub CboMaterial_Change()
    Dim XLO_CATEGORIA   As Object
    Dim XLF_SALDOATUAL As Double
    Dim XLF_SALDODIA As Double
    Dim XLT_CODALMOXARIFADO As String
    Dim XLO_ITENS As Object
    Dim XLF_ITEMNORMAL       As Double
    Dim XLF_ITEMDOADO        As Double
    Dim XLF_ITEMCONSIGNADO   As Double
    
    If CboMaterial.Text <> "" Then

'DADOS DO MATERIAL
        DatMateriais.Recordset.bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000") & _
        "-" & DatMateriais.Recordset!mate_nr_Digito.Value

'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & _
            DatMateriais.Recordset!cate_cd_categoria.Value
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA!cate_cd_estruturado, _
            XLO_CATEGORIA!cate_cd_UltNivel.Value
        XLO_CATEGORIA.Close

'SELECIONA ALMOXARIFADO
        If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
           XLT_CODALMOXARIFADO = DatCr.Recordset!cere_cd_PCR
        Else
           XLT_CODALMOXARIFADO = XFT_CODALMOXARIFADO
        End If

        'Pegar o saldo disponível para este material nesta data
        
        XFF_MENORNORMAL = 0
        XFF_MENORDOADO = 0
        XFF_MENORCONSIGNADO = 0
        LblSaldoTotal.Caption = FunValMenorSaldo( _
                                    XLT_CODALMOXARIFADO, _
                                    DatMateriais.Recordset!mate_cd_Reduzido.Value, _
                                    4, _
                                    DtpDTMovimento.Value, _
                                    XFF_MENORNORMAL, _
                                    XFF_MENORDOADO, _
                                    XFF_MENORCONSIGNADO)
        
        If XFT_ITENSMATERIAIS = "A" And XInserir = "A" Then
            If TDBGrid1.Columns("Situacao").Value <> "I" Then
                XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA & _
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
        If CDbl(LblSaldoTotal.Caption) > 0 Or XFT_TIPOTRANSF = "E" Then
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
'SELECIONA UNIDADE DE FORNECIMENTO
Private Sub CboUnidadeFornecimento_Change()
'variaveis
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
'            LblVlUnitIdexado.Caption = CDbl(LblVlUnitIdexado.Caption) * XLF_FATOR
            LblValorUnitario.Caption = CDbl(LblValorUnitario.Caption) * XLF_FATOR
            LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)
            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) / XLF_FATOR
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub
'ACIONA ALTERAÇÃO DO ITEM
Private Sub CmdAlterar_Click()
    Dim XLO_CONSITSA As ADODB.Recordset
    Dim XLO_CONSIGNA As ADODB.Recordset
    If TDBGrid1.Columns("Cod. Material") <> "" Then
        If TDBGrid1.Columns("Situacao").Value = "E" Then
            MsgBox "Este item foi excluído. Só poderá ser alterado se for recuperado através do botão de EXCLUIR.", vbCritical + vbOKOnly, "ATENÇÃO"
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
                        XLO_CONSITSA.Close
                        Exit Sub
                    End If
                End If
                XLO_CONSIGNA.Close
                XLO_CONSITSA.MoveNext
            Loop
            XLO_CONSITSA.Close
        End If
        XFT_ITENSMATERIAIS = "A"
        TDBGrid1.Enabled = False
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        LblValorUnitario.Caption = 0
        TxtVlQuantidade.Text = 0
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido =" & _
                  TDBGrid1.Columns("CodReduzido").Value & " ORDER BY mate_tx_NomeGenerico"
        subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
        XFT_UNIITEM = ""
        'Colocado no final para pegar o saldo da data atualizada e não do grid
        CboMaterial.Text = ""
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
        TxtVlQuantidade.Text = CDbl(TDBGrid1.Columns("Qtd.").Value)
        TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        
'        'Usar o calculo do saldo do combo do material
'        CboMaterial.Text = ""
'        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
'        CboMaterial.Enabled = False
        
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
'CONFIRMA INCLUSAO/ALTERAÇÃO DO ITEM
Private Sub CmdConfirmarItem_Click()
    Dim XLT_Natureza As String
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
    If CDbl(TxtVlQuantidade.Text) > CDbl(Trim(LblSaldoTotal.Caption)) And XFT_TIPOTRANSF <> "E" Then
        MsgBox "A Quantidade não pode ser Superior ao Saldo do Material", vbCritical, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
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
    If XFT_TIPOTRANSF <> "E" Then
        XLF_QUANTIDADE = CDbl(TxtVlQuantidade.Text)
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
    Else
        XLF_QTDNORMAL = CDbl(TxtVlQuantidade.Text)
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
            XLF_QTDCONSIGNADO), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        TDBGrid1.Columns(2) = CboUnidadeFornecimento.BoundText
        TDBGrid1.Columns(3) = CDbl(TxtVlQuantidade.Text)
        TDBGrid1.Columns(4) = CDbl(LblValorUnitario.Caption)
        TDBGrid1.Columns(7) = XFT_ITENSMATERIAIS
        TDBGrid1.Columns(10) = XLF_QTDNORMAL
        TDBGrid1.Columns(11) = XLF_QTDDOADO
        TDBGrid1.Columns(12) = XLF_QTDCONSIGNADO
'        TDBGrid1.Columns(13) = CDbl(Trim(LblVlUnitIdexado.Caption))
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
'ACIONA EXCLUSÃO
Private Sub CmdExcluir_Click()
    'On Error GoTo ErroExcluir
    Dim XLO_CONSITSA As ADODB.Recordset
    Dim XLO_CONSIGNA As ADODB.Recordset
    Dim XLF_QUANTIDADE As Double
    Dim XLT_CODALMOXENTRADA As String
    Dim XLT_CODALMOXSAIDA As String
    Dim XLF_QTDDOADO As Double
    Dim XLF_QTDNORMAL As Double
    Dim XLF_QTDCONSIGNADO As Double
    
    If TDBGrid1.Columns("Cod. Material") <> "" Then
        'SELECIONA ALMOXARIFADO
        XLT_CODALMOXENTRADA = ""
        XLT_CODALMOXSAIDA = ""
        If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
           XLT_CODALMOXENTRADA = DatCr.Recordset!cere_cd_PCR
        End If
        If XFT_TIPOTRANSF = "S" Or XFT_TIPOTRANSF = "T" Then
           XLT_CODALMOXSAIDA = XFT_CODALMOXARIFADO
        End If
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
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
                            MsgBox "Não é Possivel Excluir este Item, pois ele possui Quantidade " & Chr(10) & _
                            "Consignada que já foi Faturada", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
                            XLO_CONSIGNA.Close
                            XLO_CONSITSA.Close
                            Exit Sub
                        End If
                    End If
                    XLO_CONSIGNA.Close
                    XLO_CONSITSA.MoveNext
                Loop
                XLO_CONSITSA.Close
            End If
            '=============================================
            'Checar saldo para exclusão de entrada
            If XInserir = "A" And XLT_CODALMOXENTRADA <> "" Then
                XLF_QTDNORMAL = CDbl(TDBGrid1.Columns("QtdNormal"))
                XLF_QTDDOADO = CDbl(TDBGrid1.Columns("QtdDoado"))
                XLF_QTDCONSIGNADO = CDbl(TDBGrid1.Columns("QtdConsignado"))
                If funChecaSaldo("*E", _
                                 DtpDTMovimento.Value, _
                                 DtpDTMovimento.Value, _
                                 XLT_CODALMOXENTRADA, _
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
            
            '=============================================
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
                        MsgBox "Já Existe um Item Cadastrado com Este material, " & _
                        "Ele não pode ser Recuperado", vbInformation + vbOKOnly, "ATENÇÃO"
                        Exit Sub
                    End If
                End If
            Next
            
            '===================================================================================================
            'CHECA SALDO PARA POSSIBILITAR RECUPERAÇÃO DA SAIDA
            If XInserir = "A" And XLT_CODALMOXSAIDA <> "" Then
                XLF_QTDNORMAL = CDbl(FunNuloVal(TDBGrid1.Columns("QtdNormal")))
                XLF_QTDDOADO = CDbl(FunNuloVal(TDBGrid1.Columns("QtdDoado")))
                XLF_QTDCONSIGNADO = CDbl(FunNuloVal(TDBGrid1.Columns("QtdConsignado")))
                If funChecaSaldo("S", _
                                 DtpDTMovimento.Value, _
                                 DtpDTMovimento.Value, _
                                 XLT_CODALMOXSAIDA, _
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
'ACIONA INCLUSÃO
Private Sub CmdInserir_Click()
    If (XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T") And CboCr.BoundText = "" Then
        MsgBox "Defina o Centro de Custo de Origem primeiro.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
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

Private Sub CmdLimpaCr_Click()
    CboCr.BoundText = ""
End Sub


Private Sub CmdLimpaCrDestino_Click()
    CboCRDestino.BoundText = ""
End Sub


Private Sub CmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub
'Cancela operacao
Private Sub CmdRetornar_Click()
    Unload Me
End Sub
'CANCELA INCLUSÃO/ALTERAÇÃO DO ITEM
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
    Dim XLT_CODALMOXENTRADA As String
    Dim XLT_CODALMOXSAIDA As String
    Dim XLD_DATALIMITE      As Date
    
    'SELECIONA ALMOXARIFADO
    XFB_CHECASALDO = True
    XLT_CODALMOXENTRADA = ""
    XLT_CODALMOXSAIDA = ""
    If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
       XLT_CODALMOXENTRADA = DatCr.Recordset!cere_cd_PCR
    End If
    If XFT_TIPOTRANSF = "S" Or XFT_TIPOTRANSF = "T" Then
       XLT_CODALMOXSAIDA = XFT_CODALMOXARIFADO
    End If
'CHECA SALDO DO MATERIAL
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
            '===================================================================================================
            XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, 10)
            XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, 11)
            XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, 12)
            If XLT_CODALMOXSAIDA <> "" Then
                If funChecaSaldo("S", _
                                 DtpDTMovimento.Value, _
                                 DtpDTMovimento.Value, _
                                 XFT_CODALMOXARIFADO, _
                                 CLng(Chave), _
                                 VFX_ITENS(XGI_INDICE, 0), _
                                 VFX_ITENS(XGI_INDICE, 1), _
                                 VFX_ITENS(XGI_INDICE, 2), _
                                 VFX_ITENS(XGI_INDICE, 6), _
                                 XLF_QTDNORMAL, _
                                 XLF_QTDDOADO, _
                                 XLF_QTDCONSIGNADO) Then
                    XFB_CHECASALDO = False
                    Exit Sub
                End If
            End If
            '===================================================================================================
            If XLT_CODALMOXENTRADA <> "" And XInserir = "A" Then
                If XFD_DATENTRADA > DtpDTMovimento.Value Then
                    XLD_DATALIMITE = DtpDTMovimento.Value
                Else
                    XLD_DATALIMITE = XFD_DATENTRADA
                End If
                If funChecaSaldo("E", _
                                 XLD_DATALIMITE, _
                                 DtpDTMovimento.Value, _
                                 XFT_CODALMOXARIFADO, _
                                 CLng(Chave), _
                                 VFX_ITENS(XGI_INDICE, 0), _
                                 VFX_ITENS(XGI_INDICE, 1), _
                                 VFX_ITENS(XGI_INDICE, 2), _
                                 VFX_ITENS(XGI_INDICE, 6), _
                                 XLF_QTDNORMAL, _
                                 XLF_QTDDOADO, _
                                 XLF_QTDCONSIGNADO) Then
                    Exit Sub
                End If
            End If
            '===================================================================================================
        End If
    Next
End Sub


'Carregando Formulario
Private Sub Form_Load()
    Set Formulario = FrmTransferencia


'SELECIONA CENTRO DE CUSTOS DESTINO
    If XFT_TIPOTRANSF = "E" Then
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
                  "AND cere_bl_ContrAlmoxarifado='S' AND cere_cd_Pcr <> '" & XFT_CODALMOXARIFADO & "'"
        subConectarControleDadosNV DatCr, XGT_SQL, Estatico
    ElseIf XFT_TIPOTRANSF = "S" Then
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
                  "AND cere_bl_ContrAlmoxarifado='S' AND cere_cd_Pcr <> '" & XFT_CODALMOXARIFADO & "'"
        subConectarControleDadosNV DatCRDEstino, XGT_SQL, Estatico
    Else
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
                  "AND cere_bl_ContrAlmoxarifado='S'"
        subConectarControleDadosNV DatCr, XGT_SQL, Estatico
        XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
                  "AND cere_bl_ContrAlmoxarifado='S'"
        subConectarControleDadosNV DatCRDEstino, XGT_SQL, Estatico
    End If

'PREPARA PAINEL INFORMATIVO DO MATERIAL
'Valores padrão
    Call subPreparaPainel
    Call subAjustaPorTransferencia
        
    If XFT_TIPOTRANSF = "E" Then
        Me.Caption = Me.Caption & " - Entrada"
        XFL_CODENTRADA = Chave
    ElseIf XFT_TIPOTRANSF = "S" Then
        Me.Caption = Me.Caption & " - Saída"
        XFL_CODSAIDA = Chave
    Else
        Me.Caption = Me.Caption & " - Transferência"
        XFL_CODENTRADA = Chave
        XFL_CODSAIDA = Chave
    End If
    If XInserir = "I" Then
        'Me.Caption = Me.Caption & " - Inclusão"
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        'Me.Caption = Me.Caption & " - Alteração"
        subPreencheCampos
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    Dim XLT_ALMOXARIFADO As String
    Dim XLL_TOP As Long
'Ajusta painel principal
'    XLL_TOP = 300
'    LblCr.Top = XLL_TOP
'    MskCr.Top = XLL_TOP
'    CboCr.Top = XLL_TOP
'    CmdLimpaCr.Top = XLL_TOP
'    XLL_TOP = 800
'    LblRequisicao.Top = XLL_TOP
'    TxtNRequisicao.Top = XLL_TOP
'    LblDtTransferencia.Top = XLL_TOP
'    DtpDTMovimento.Top = XLL_TOP
'    LblVlTotal.Top = XLL_TOP
'    LblValorTotal.Top = XLL_TOP
'
'    LblNumDoc.Caption = ""
'    LblNumDoc.Visible = False
'    LblNDocumento.Visible = False
'    If XGT_ESTOQUEENTRADA = 5 And XGT_ESTOQUESAIDA = 0 Then
'        LblCr.Caption = LblCr.Caption & " Origem:"
'    Else
'        LblCr.Caption = LblCr.Caption & " Destino:"
'    End If
    CboCr.BoundText = ""
    MskCr.Mask = pPCRmascara
    MskCr.PromptInclude = False
    MskCr.Text = ""
    MskCr.PromptInclude = True
    MskCRDestino.Mask = pPCRmascara
    MskCRDestino.PromptInclude = False
    MskCRDestino.Text = ""
    MskCRDestino.PromptInclude = True
    'Centro de Custo Origem Default
    Dim XLO_EXISTE As Object
    XGT_SQL = "SELECT * FROM CentroResultados " & _
               "WHERE cere_cd_PCR ='" & XFT_CODALMOXARIFADO & "'"
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
    If Not XLO_EXISTE.EOF Then
        If XFT_TIPOTRANSF = "T" Then
            CboCr.BoundText = XLO_EXISTE!cere_cd_estruturado
        End If
    End If
    XLO_EXISTE.Close
    
    
    TxtNRequisicao.Text = ""
    DtpDTMovimento.Value = Date
    LblValorTotal.Caption = FunFormtCasaDesc("0", 0)
    XFD_DATAORIGINAL = 0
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
    Dim XLO_TRANSFERENCIA As ADODB.Recordset    'QUERY DA TRANSFERENCIA
    Dim XLL_CODMATATUAL As Long
    Dim XLT_CODMATERIAL As String
    Dim XLO_ITENS   As ADODB.Recordset
    Dim XLL_ENTRADA As Long
    Dim XLF_QUANT   As Double
    Dim XLT_Natureza As String

'INICIA VETOR E GRID
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True

'SELECIONA A SAIDA
    If XFT_TIPOTRANSF = "E" Then
        XGT_SQL = "SELECT * FROM ConsESTTransEntrada WHERE CodEntrada =" & XFL_CODENTRADA
        'LblCr.Caption = LblCr.Caption & " Origem:"
    Else
        XGT_SQL = "SELECT * FROM ConsESTTransSaida WHERE CodSaida =" & XFL_CODSAIDA
        'LblCr.Caption = LblCr.Caption & " Destino:"
    End If
    SubQOpenRecordset XLO_TRANSFERENCIA, XGT_SQL, Estatico
    If Not XLO_TRANSFERENCIA.EOF Then
        LblNumDoc.Caption = XLO_TRANSFERENCIA!NotaFiscal.Value
        If XFT_TIPOTRANSF = "E" Then
            DatCr.Recordset.MoveFirst
            DatCr.Recordset.Find "cere_cd_pcr = '" & XLO_TRANSFERENCIA!CrOrigem.Value & "'"
            CboCr.BoundText = DatCr.Recordset!cere_cd_estruturado.Value
            MskCr.Enabled = False
            CboCr.Enabled = False
            CmdLimpaCr.Enabled = False
        Else
            DatCRDEstino.Recordset.MoveFirst
            DatCRDEstino.Recordset.Find "cere_cd_pcr = '" & XLO_TRANSFERENCIA!CrDestino.Value & "'"
            CboCRDestino.BoundText = DatCRDEstino.Recordset!cere_cd_estruturado.Value
            MskCRDestino.Enabled = False
            CboCRDestino.Enabled = False
            CmdLimpaCrDestino.Enabled = False
        End If
        If Not IsNull(XLO_TRANSFERENCIA!codEntrada) Then
            XFL_CODENTRADA = XLO_TRANSFERENCIA!codEntrada
        Else
            XFL_CODENTRADA = 0
        End If
        If Not IsNull(XLO_TRANSFERENCIA!CodSaida) Then
            XFL_CODSAIDA = XLO_TRANSFERENCIA!CodSaida
        Else
            XFL_CODSAIDA = 0
        End If
        TxtNRequisicao.Text = FunNulo(XLO_TRANSFERENCIA!NrRequisicao.Value)
        TxtNRequisicao.Enabled = False
        DtpDTMovimento.Value = FunNulo(XLO_TRANSFERENCIA!DtMovimento.Value)
        XFD_DATENTRADA = DtpDTMovimento.Value
        XFD_DATAORIGINAL = XLO_TRANSFERENCIA!DtMovimento.Value
        'DtpDTMovimento.Enabled = False
        LblValorTotal.Caption = FunNuloVal(XLO_TRANSFERENCIA!VlTransferencia.Value)
        LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 2)
        'seleciona chaves
        'ITENS
        If XFT_TIPOTRANSF = "E" Then
            XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & XFL_CODENTRADA & _
                      " ORDER BY enma_nr_Ordem, mate_cd_Reduzido, iten_cd_Codigo"
        Else
            XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA & _
                      " ORDER BY sama_nr_Ordem, mate_cd_Reduzido, itsa_cd_Codigo"
        End If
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
                If XFT_TIPOTRANSF = "E" Then
                    XLF_QUANT = CDbl(FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value))
                    VFX_ITENS(XGI_INDICE, 4) = FunNuloVal(XLO_ITENS!iten_vl_Unitarioitem.Value)
                    VFX_ITENS(XGI_INDICE, 8) = FunNuloVal(XLO_ITENS!iten_cd_Codigo.Value)
                    XLT_Natureza = FunNulo(XLO_ITENS!iten_cd_NaturezaItem.Value)
                Else
                    XLF_QUANT = CDbl(FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value))
                    VFX_ITENS(XGI_INDICE, 4) = FunNuloVal(XLO_ITENS!itsa_vl_Unitario.Value)
                    VFX_ITENS(XGI_INDICE, 8) = FunNuloVal(XLO_ITENS!itsa_cd_Codigo.Value)
                    XLT_Natureza = FunNulo(XLO_ITENS!itsa_cd_NaturezaItem.Value)
                End If
                VFX_ITENS(XGI_INDICE, 0) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!mate_tx_NomeGenerico.Value)
                VFX_ITENS(XGI_INDICE, 2) = FunNulo(XLO_ITENS!unfo_cd_UnidadeFornecimento.Value)
                VFX_ITENS(XGI_INDICE, 3) = CDbl(VFX_ITENS(XGI_INDICE, 3)) + XLF_QUANT
                VFX_ITENS(XGI_INDICE, 5) = FunNulo(XLO_ITENS!mate_cd_Estoque.Value)
                VFX_ITENS(XGI_INDICE, 6) = FunNulo(XLO_ITENS!mate_cd_Reduzido.Value)
                VFX_ITENS(XGI_INDICE, 7) = ""
                VFX_ITENS(XGI_INDICE, 9) = FunNuloVal(XLO_ITENS!cate_cd_categoria.Value)
                Select Case XLT_Natureza
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 10) = XLF_QUANT
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 11) = XLF_QUANT
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 12) = XLF_QUANT
                End Select
                XLO_ITENS.MoveNext
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
        If XLO_TRANSFERENCIA!apl.Value = "S" Then
            CmdInserir.Enabled = False
            CmdAlterar.Enabled = False
            CmdExcluir.Enabled = False
            CmdGravar.Enabled = False
            If XFT_TIPOTRANSF = "E" Then
                MsgBox "Esta Entrada trata-se de uma Aplicação Direta, " & _
                "Não é Possivel efetuar alterações nela", vbCritical + vbApplicationModal + vbOKOnly, _
                "ATENÇÃO"
            Else
                MsgBox "Esta Saída trata-se de uma Aplicação Direta, " & _
                "Não é Possivel efetuar alterações nela", vbCritical + vbApplicationModal + vbOKOnly, _
                "ATENÇÃO"
            End If
        End If
    End If
    XLO_TRANSFERENCIA.Close
    Screen.MousePointer = vbDefault
End Sub
' gravação de registro
Private Sub CmdGravar_Click() '
'TRATAMENTO DE ERRO
'    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLO_CALCULOCMSALDO  As ADODB.Recordset   'QUERY QUE ARMANEZA CONSULTA DE CALCULO
    Dim VLX_ITENS           As New XArray        'VETOR PARA CALCULO

'DEFINIR NÚMERO DA REQUISIÇÃO, CASO NÃO TENHA SIDO DIGITADO
    If TxtNRequisicao.Text = "" Then
        TxtNRequisicao.Text = CStr(FunChecarNumRM())
    End If

'CHECAGEM DAS INFORMAÇÕES
    If funChecarCampos Then Exit Sub

    Screen.MousePointer = vbHourglass
    Conexao.BeginTrans

'GRAVA A SAIDA DO MATERIAL
    LblNumDoc.Caption = ""
    If XFT_TIPOTRANSF = "S" Or XFT_TIPOTRANSF = "T" Then
        SubGravaSaida
        XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XFL_CODSAIDA
    End If

'GRAVA A ENTRADA DO MATERIAL
    If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
        SubGravaEntrada
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & XFL_CODENTRADA
    End If
    
'ARMAZENA OS ITENS NA ARRAY PARA O CALCULO DE SALDO DO MATERIAL
    SubQOpenRecordset XLO_CALCULOCMSALDO, XGT_SQL, Estatico
    VLX_ITENS.ReDim 0, XLO_CALCULOCMSALDO.RecordCount - 1, 0, 14
    XGI_INDICE = -1
    Do While Not XLO_CALCULOCMSALDO.EOF
        XGI_INDICE = XGI_INDICE + 1
        VLX_ITENS(XGI_INDICE, 9) = XLO_CALCULOCMSALDO!mate_cd_Reduzido.Value
        If XFT_TIPOTRANSF = "S" Then
            VLX_ITENS(XGI_INDICE, 14) = XLO_CALCULOCMSALDO!itsa_cd_NaturezaItem.Value
        Else
            VLX_ITENS(XGI_INDICE, 14) = XLO_CALCULOCMSALDO!iten_cd_NaturezaItem.Value
        End If
        XLO_CALCULOCMSALDO.MoveNext
    Loop

    'ATUALIZA SALDO DO MATERIAL E CUSTO MEDIO
    SubSaldoCMTotal VLX_ITENS, False, DtpDTMovimento.Value
    
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault
    If XFT_TIPOTRANSF = "E" Then
        Chave = XFL_CODENTRADA
    ElseIf XFT_TIPOTRANSF = "S" Then
        Chave = XFL_CODSAIDA
    Else
        If DatCRDEstino.Recordset!cere_cd_PCR = XFT_CODALMOXARIFADO Then
            Chave = XFL_CODENTRADA
        ElseIf DatCr.Recordset!cere_cd_PCR = XFT_CODALMOXARIFADO Then
            Chave = XFL_CODSAIDA
        Else
            Chave = 0
        End If
    End If
    Unload Formulario
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Screen.MousePointer = vbDefault
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmTransferencia
    Formulario.Top = 1000
    Formulario.Left = 0
    If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
        If MskCr.Enabled Then
            MskCr.SetFocus
        End If
    Else
        If MskCRDestino.Enabled Then
            MskCRDestino.SetFocus
        End If
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean

'VARIAVEIS
    Dim XLO_REQUISICAO As ADODB.Recordset   'QUERY DA REQUISICAO
    Dim XLO_SALDO As ADODB.Recordset    'QUERY DE SALDO
    Dim XLF_SALDON As Double            'SALDO NORMAL
    Dim XLF_SALDOD As Double            'SALDO DOADO
    Dim XLF_SALDOC As Double            'SALDO CONSIGNADO
    Dim XLT_CODALMOXARIFADO As String
    funChecarCampos = True

'CHECA CAMPOS OBRIGATORIOS
    
    If XFT_TIPOTRANSF = "S" Or XFT_TIPOTRANSF = "T" Then
        If FunObrigatorioCBO(CboCRDestino, "O Centro de Custo de destino é Obrigatório") Then Exit Function
    End If
    If XFT_TIPOTRANSF = "E" Or XFT_TIPOTRANSF = "T" Then
        If FunObrigatorioCBO(CboCr, "O Centro de Custo de Origem é Obrigatório") Then Exit Function
    End If
    If XFT_TIPOTRANSF = "T" Then
        If CboCr.BoundText = CboCRDestino.BoundText Then
            MsgBox "O Centro de Custo de Origem DEVE ser diferente do Centro de Custo de destino."
            Exit Function
        End If
    End If
    If FunObrigatorioTXT(TxtNRequisicao, "O Nº da Requisição é Obrigatório") Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 7) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If

'VERIFICA DATA DO MOVIMENTO
    If DtpDTMovimento.Value > Date Then
        MsgBox "A data de Transferência não pode ser Superior a data Corrente", _
        vbInformation + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If

'VERIFICA SE REQUISIÇÃO JÁ FOI CADASTRADO
    If XInserir = "I" Then
        XGT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE empr_cd_empresa=" & _
        PCodEmpresa & " AND sama_nr_Requisicao='" & TxtNRequisicao.Text & "'"
        SubQOpenRecordset XLO_REQUISICAO, XGT_SQL, Estatico
        If Not XLO_REQUISICAO.EOF Then
            MsgBox "Nº de Requisição já Cadastra", _
            vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            XLO_REQUISICAO.Close
            Set XLO_REQUISICAO = Nothing
            Exit Function
        End If
        XLO_REQUISICAO.Close
        Set XLO_REQUISICAO = Nothing
    End If

'verifica se existe cotação do indexador para a data
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function

'CHECA SALDO DO MATERIAL
    Call DtpDTMovimento_Change
    If Not XFB_CHECASALDO Then
        Exit Function
    End If
    
    funChecarCampos = False
End Function

Private Sub LblNovoDoacao_Click()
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
Private Sub MskCr_GotFocus()
    subSelecionaMSK MskCr
End Sub


Private Sub MskCrOrigem_LostFocus()
    MskCr.PromptInclude = False
    If Len(Trim(MskCr.Text)) <> 0 Then
        MskCr.Text = Format(MskCr.Text, Replace(pPCRmascara, "9", "0"))
        MskCr.PromptInclude = True
        CboCr.BoundText = MskCr.Text
        If CboCr.Text = "" Then
            MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCr.SetFocus
        End If
    End If
    MskCr.PromptInclude = True
End Sub


Private Sub MskCr_LostFocus()
    MskCr.PromptInclude = False
    If Len(Trim(MskCr.Text)) <> 0 Then
        MskCr.PromptInclude = True
        CboCr.BoundText = MskCr.Text
        If CboCr.Text = "" Then
            MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCr.SetFocus
        End If
    End If
    MskCr.PromptInclude = False
End Sub

Private Sub MskCrDestino_GotFocus()
    subSelecionaMSK MskCRDestino
End Sub

Private Sub MskCrDestino_LostFocus()
    MskCRDestino.PromptInclude = False
    If Len(Trim(MskCRDestino.Text)) <> 0 Then
        MskCRDestino.PromptInclude = True
        CboCRDestino.BoundText = MskCRDestino.Text
        If CboCRDestino.Text = "" Then
            MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCRDestino.SetFocus
        End If
    End If
    MskCRDestino.PromptInclude = True
End Sub


Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TxtNRequisicao_LostFocus()
    TxtNRequisicao.Text = UCase(TxtNRequisicao.Text)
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
            TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
            'distribuição pela natureza
            XLF_SALDOTOTAL = CDbl(Trim(LblSaldoTotal.Caption))
            If CDbl(TxtVlQuantidade.Text) <= CDbl(XLF_SALDOTOTAL) Then
'                LblNovoNormal.Caption = 0
'                LblNovoDoacao.Caption = 0
'                LblNovoConsignacao.Caption = 0
'                If CDbl(TxtVlQuantidade.Text) <= CDbl(Trim(LblNormal.Caption)) Then
'                    LblNovoNormal.Caption = CDbl(TxtVlQuantidade.Text)
'                Else
'                    LblNovoNormal.Caption = CDbl(Trim(LblNormal.Caption))
'                    XLF_SALDO = CDbl(TxtVlQuantidade.Text) - CDbl(Trim(LblNormal.Caption))
'                    If XLF_SALDO <= CDbl(Trim(LblDoacao.Caption)) Then
'                        LblNovoDoacao.Caption = XLF_SALDO
'                    Else
'                        LblNovoDoacao.Caption = CDbl(Trim(LblDoacao.Caption))
'                        XLF_SALDO = XLF_SALDO - CDbl(Trim(LblDoacao.Caption))
'                        LblNovoConsignacao.Caption = XLF_SALDO
'                    End If
'                End If
            Else
                If XFT_TIPOTRANSF <> "E" Then
                    MsgBox "A Quantidade Solicita não pode ser Superior ao Saldo", vbCritical, "ATENÇÃO"
                End If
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
    LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 0)
End Sub

Public Sub SubGravaSaida()
'variaveis
    Dim XLO_SAIDA           As ADODB.Recordset  'QUERY QUE ARMAZENA A SAIDA
    Dim XLO_ITSAIDA         As ADODB.Recordset  'QUERY QUE ARMAZENA OS ITENS DE SAIDA
    Dim XLI_INDNATU         As Integer          'ARMAZENA INDICE DE PESQUISA DA NATUREZA
    Dim XLT_NATITEM         As String           'ARMAZENA A NATURAZA DO ITEM
    Dim XLI_NATUIND         As Integer          'armazena o indice da coluna da nat item
    Dim XLL_CODITEM         As Long             'codigo do item
    Dim XLT_CODALMOX        As String

    If XFT_TIPOTRANSF = "T" Then
        XLT_CODALMOX = DatCr.Recordset!cere_cd_PCR.Value
    Else
        XLT_CODALMOX = XFT_CODALMOXARIFADO
    End If
    If XInserir = "I" Then
    'INCLUSAO
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
    'DADOS DA NOTA
        XLO_SAIDA!sama_dt_Saida.Value = DtpDTMovimento.Value
'        If XGT_ESTOQUEENTRADA = 5 And XGT_ESTOQUESAIDA = 0 Then
'            XLO_SAIDA!cere_cd_PcrOrigem.Value = DatCr.Recordset!cere_cd_Pcr.Value
'            XLO_SAIDA!cere_cd_PcrDestino.Value = XFT_CODALMOXARIFADO
'        Else
        XLO_SAIDA!cere_cd_PcrOrigem.Value = XLT_CODALMOX
        XLO_SAIDA!cere_cd_PcrDestino.Value = DatCRDEstino.Recordset!cere_cd_PCR.Value
'        End If
        XLO_SAIDA!sama_nr_Requisicao.Value = FunNulo(TxtNRequisicao.Text)
        XLO_SAIDA!sama_tx_AplicacaoDireta.Value = "N"
        XLO_SAIDA!sama_cd_NaturezaDocumento.Value = "1" 'XGT_ESTOQUESAIDA
    Else
    'ALTERAÇÃO
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
    'VALORES
    XLO_SAIDA!sama_vl_TotalSaida.Value = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_SAIDA!func_cd_operador.Value = func_cd_operador
    XLO_SAIDA.Update

    'SELECIONA O NUMERO DA SAIDA PARA ARMAZENA NO NUMERO DA NOTA FISCAL
    XFL_CODSAIDA = XLO_SAIDA!sama_nr_Ordem.Value
    Chave = XLO_SAIDA!sama_nr_Ordem.Value
    XLO_SAIDA.Close
    LblNumDoc.Caption = Format(XFL_CODSAIDA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
              LblNumDoc.Caption & "', sama_nr_serie = 'U' WHERE sama_nr_Ordem= " & XFL_CODSAIDA
    Conexao.Execute XGT_SQL

    'GRAVA ITENS
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
              XFL_CODSAIDA
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Dinamico
    'SELEÇÃO DOS ITEMS
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        For XLI_INDNATU = 0 To 2
            'SELEÇÃO DA NATUREZA DO SITEM
            Select Case XLI_INDNATU
                Case 0
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='N'"
                    XLT_NATITEM = "N"
                    XLI_NATUIND = 10
                Case 1
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='D'"
                    XLT_NATITEM = "D"
                    XLI_NATUIND = 11
                Case 2
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='C'"
                    XLT_NATITEM = "C"
                    XLI_NATUIND = 12
            End Select
            XLO_ITSAIDA.Filter = XGT_SQL
            'VERIFICA SE ITEM FOI EXCLUIDO
            If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                If CDbl(VFX_ITENS(XGI_INDICE, XLI_NATUIND)) > 0 Then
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
                    XLO_ITSAIDA!itsa_vl_Unitario.Value = CDbl(VFX_ITENS(XGI_INDICE, 4))
                    XLO_ITSAIDA!itsa_vl_QuantSaida.Value = CDbl(VFX_ITENS(XGI_INDICE, _
                        XLI_NATUIND))
                    XLO_ITSAIDA!itsa_vl_CustoIndexador.Value = FunValSaldoCMMaterial(XLT_CODALMOX, _
                                VFX_ITENS(XGI_INDICE, 6), 6, DtpDTMovimento.Value)
                    XLO_ITSAIDA!itsa_dt_Movimento.Value = DtpDTMovimento.Value
                    XLO_ITSAIDA.Update
                Else
                    If XLO_ITSAIDA.RecordCount <> 0 Then
                        XLO_ITSAIDA.Delete
                        XLO_ITSAIDA.Update
                    End If
                End If
            Else
                If XLO_ITSAIDA.RecordCount <> 0 Then
                    XLO_ITSAIDA.Delete
                    XLO_ITSAIDA.Update
                End If
            End If
        Next
    Next
    XLO_ITSAIDA.Close

End Sub

Public Sub SubGravaEntrada()
'variaveis
    Dim XLO_ENTRADA     As ADODB.Recordset  'QUERY DE ENTRADA
    Dim XLO_ITEMENTRADA As ADODB.Recordset  'QUERY DOS ITENS DE ENTRADA
    Dim XLO_ITEMSAIDA   As ADODB.Recordset  'QUERY DOS ITENS DE SAIDA
    Dim XLI_INDNATU As Integer
    Dim XLT_NATITEM As String
    Dim XLI_NATUIND As Integer

    'GRAVA A ENTRADA
    If XInserir = "I" Then
        'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = -1"
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
        XLO_ENTRADA.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
        XLO_ENTRADA!cere_cd_PcrSaida = DatCr.Recordset!cere_cd_PCR
        
'        If XGT_ESTOQUEENTRADA = 5 And XGT_ESTOQUESAIDA = 0 Then
'            XLO_ENTRADA!cere_cd_PcrEntrada = XFT_CODALMOXARIFADO
'            XLO_ENTRADA!cere_cd_PcrSaida = DatCr.Recordset!cere_cd_Pcr
'        Else
'            XLO_ENTRADA!cere_cd_PcrEntrada = DatCr.Recordset!cere_cd_Pcr
'            XLO_ENTRADA!cere_cd_PcrSaida = XFT_CODALMOXARIFADO
'        End If
        XLO_ENTRADA!enma_tx_PossuiAF = "N"
        XLO_ENTRADA!enma_tx_FreteFob = "N"
        XLO_ENTRADA!enma_tx_AplicacaoDireta = "N"
        XLO_ENTRADA!enma_nr_requisicao = TxtNRequisicao.Text
        'O codigo de saida só deverá ser gravado se for uma transferência completa
        'A natureza do documento passa a ser 6, caso seja uma Entrada isolada e não
        'há preenchimento do código de saída, pois não houve saída.
        If XFT_TIPOTRANSF = "T" Then
            XLO_ENTRADA!cere_cd_PcrEntrada = DatCRDEstino.Recordset!cere_cd_PCR
            XLO_ENTRADA!sama_nr_Ordem = XFL_CODSAIDA
            XLO_ENTRADA!enma_cd_NaturezaDocumento = "5"
        Else
            XLO_ENTRADA!cere_cd_PcrEntrada = XFT_CODALMOXARIFADO
            XLO_ENTRADA!enma_cd_NaturezaDocumento = "6"
        End If
    Else
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem =" & XFL_CODENTRADA
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
    End If
    XLO_ENTRADA!func_cd_operador = func_cd_operador
    XLO_ENTRADA!enma_dt_Emissao = DtpDTMovimento.Value
    XLO_ENTRADA!enma_dt_Entrada = DtpDTMovimento.Value
    XLO_ENTRADA!enma_vl_ValorMercadoria = LblValorTotal.Caption
    XLO_ENTRADA.Update
    XFL_CODENTRADA = XLO_ENTRADA!enma_nr_Ordem
    'Setar o número de documento, caso seja uma entrada isolada
    If LblNumDoc.Caption = "" Then
        LblNumDoc.Caption = Format(XFL_CODENTRADA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE EntradaMateriais SET enma_nr_NotaFiscal='" & _
                LblNumDoc.Caption & _
                "', enma_nr_serie = 'U' WHERE enma_nr_Ordem=" & XFL_CODENTRADA
    Conexao.Execute XGT_SQL
    'Gravar o código de entrada no registro de saída, caso seja uma transferência completa
    If XFT_TIPOTRANSF = "T" Then
        XGT_SQL = "UPDATE SaidaMateriais SET enma_nr_Ordem=" & XFL_CODENTRADA & " WHERE sama_nr_Ordem = " & XFL_CODSAIDA
        Conexao.Execute XGT_SQL
    End If
    XLO_ENTRADA.Close


    'GRAVA ITENS
    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
              XFL_CODENTRADA
    SubQOpenRecordset XLO_ITEMENTRADA, XGT_SQL, Dinamico
    'SELEÇÃO DOS ITEMS
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        For XLI_INDNATU = 0 To 2
            'SELEÇÃO DA NATUREZA DO SITEM
            Select Case XLI_INDNATU
                Case 0
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND iten_cd_NaturezaItem='N'"
                    XLT_NATITEM = "N"
                    XLI_NATUIND = 10
                Case 1
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND iten_cd_NaturezaItem='D'"
                    XLT_NATITEM = "D"
                    XLI_NATUIND = 11
                Case 2
                    XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND iten_cd_NaturezaItem='C'"
                    XLT_NATITEM = "C"
                    XLI_NATUIND = 12
            End Select
            XLO_ITEMENTRADA.Filter = XGT_SQL
            'VERIFICA SE ITEM FOI EXCLUIDO
            If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
                If CDbl(VFX_ITENS(XGI_INDICE, XLI_NATUIND)) > 0 Then
                    If XLO_ITEMENTRADA.RecordCount = 0 Then
                        XLO_ITEMENTRADA.AddNew
                        XLO_ITEMENTRADA!enma_nr_Ordem.Value = XFL_CODENTRADA
                        XLO_ITEMENTRADA!mate_cd_Reduzido.Value = VFX_ITENS(XGI_INDICE, 6)
                        XLO_ITEMENTRADA!iten_cd_NaturezaItem.Value = XLT_NATITEM
                        XLO_ITEMENTRADA!iten_cd_Movestoque = FunPegaGuardaUltimo("E")
'                    Else
'                        XLL_CODITEM = XLO_ITEMENTRADA!iten_cd_Codigo.Value
                    End If
                    XLO_ITEMENTRADA!unfo_cd_UnidadeFornecimento.Value = VFX_ITENS(XGI_INDICE, 2)
                    XLO_ITEMENTRADA!iten_vl_Unitarioitem.Value = CDbl(VFX_ITENS(XGI_INDICE, 4))
                    XLO_ITEMENTRADA!iten_vl_QuantItem.Value = CDbl(VFX_ITENS(XGI_INDICE, _
                        XLI_NATUIND))
                    XLO_ITEMENTRADA!iten_vl_PercIPI = 0
'                    XLO_ITEMENTRADA!iten_vl_CustoIndexador.Value = CDbl(VFX_ITENS(XGI_INDICE, 16))
                    XLO_ITEMENTRADA!iten_dt_Movimento.Value = DtpDTMovimento.Value
                    XLO_ITEMENTRADA.Update
                Else
                    If XLO_ITEMENTRADA.RecordCount <> 0 Then
                        XLO_ITEMENTRADA.Delete
                        XLO_ITEMENTRADA.Update
                    End If
                End If
            Else
                If XLO_ITEMENTRADA.RecordCount <> 0 Then
                    XLO_ITEMENTRADA.Delete
                    XLO_ITEMENTRADA.Update
                End If
            End If
        Next
    Next
    XLO_ITEMENTRADA.Close


End Sub
