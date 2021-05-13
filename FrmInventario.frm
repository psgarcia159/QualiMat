VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmInventario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Manutenção do Ajuste de Inventário"
   ClientHeight    =   6480
   ClientLeft      =   690
   ClientTop       =   1710
   ClientWidth     =   9495
   Icon            =   "FrmInventario.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6480
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdGravar 
      Caption         =   "Gravar"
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
      Left            =   3000
      TabIndex        =   49
      Top             =   6000
      Width           =   1335
   End
   Begin Threed.SSPanel PanCadItem 
      Height          =   2100
      Left            =   450
      TabIndex        =   14
      Top             =   2370
      Visible         =   0   'False
      Width           =   8715
      _Version        =   65536
      _ExtentX        =   15372
      _ExtentY        =   3704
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
         Left            =   6960
         TabIndex        =   27
         Text            =   "TxtVlCustomedio"
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox CboNatureza 
         Height          =   315
         ItemData        =   "FrmInventario.frx":000C
         Left            =   1680
         List            =   "FrmInventario.frx":0019
         Style           =   2  'Dropdown List
         TabIndex        =   21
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
         Left            =   4890
         TabIndex        =   29
         Top             =   1680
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
         Left            =   3600
         TabIndex        =   28
         Top             =   1680
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6960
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
         Width           =   8475
         _Version        =   65536
         _ExtentX        =   14949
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
            Bindings        =   "FrmInventario.frx":003A
            Height          =   330
            Left            =   1920
            TabIndex        =   18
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
            Left            =   8040
            TabIndex        =   19
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmInventario.frx":0055
            Picture         =   "FrmInventario.frx":04A7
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
            TabIndex        =   43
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
            TabIndex        =   42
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
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   39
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
            TabIndex        =   38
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
            TabIndex        =   37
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
            TabIndex        =   36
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
            TabIndex        =   35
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
            TabIndex        =   34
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
            TabIndex        =   32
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
            TabIndex        =   16
            Top             =   165
            Width           =   765
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmInventario.frx":05B9
         Height          =   330
         Left            =   1680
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
         Left            =   60
         TabIndex        =   46
         Top             =   1530
         Width           =   1560
      End
      Begin VB.Label LblSaldoTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblSaldoTotal"
         Enabled         =   0   'False
         Height          =   330
         Left            =   1680
         TabIndex        =   45
         Top             =   1455
         Width           =   1575
      End
      Begin VB.Label LblNatureza 
         Alignment       =   1  'Right Justify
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
         Height          =   210
         Left            =   120
         TabIndex        =   20
         Top             =   772
         Width           =   1485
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
         Left            =   120
         TabIndex        =   22
         Top             =   1132
         Width           =   1485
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
         Left            =   5640
         TabIndex        =   26
         Top             =   1125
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
         Left            =   5400
         TabIndex        =   24
         Top             =   765
         Width           =   1485
      End
   End
   Begin VB.CommandButton cmdGravarAntigo 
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
      Left            =   720
      TabIndex        =   30
      Top             =   6000
      Visible         =   0   'False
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
      TabIndex        =   31
      Top             =   6000
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatMateriais 
      Height          =   330
      Left            =   6600
      Top             =   5760
      Visible         =   0   'False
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
      Left            =   120
      Top             =   5760
      Visible         =   0   'False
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
      Height          =   5895
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      _Version        =   65536
      _ExtentX        =   16325
      _ExtentY        =   10398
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
      Begin VB.TextBox TxtHistorico 
         Height          =   735
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   47
         Top             =   5040
         Width           =   9015
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   1920
         TabIndex        =   6
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CalendarTitleBackColor=   -2147483637
         CalendarTrailingForeColor=   0
         Format          =   68157441
         CurrentDate     =   37410
      End
      Begin Threed.SSFrame FraItens 
         Height          =   3375
         Left            =   120
         TabIndex        =   9
         Top             =   1320
         Width           =   9015
         _Version        =   65536
         _ExtentX        =   15901
         _ExtentY        =   5953
         _StockProps     =   14
         Caption         =   " Itens Inventariados "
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
            TabIndex        =   12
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
            TabIndex        =   13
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
            TabIndex        =   11
            Top             =   240
            Width           =   1245
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   3045
            Left            =   120
            TabIndex        =   10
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
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=3572"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=3493"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=24540316"
            Splits(0)._ColumnProps(19)=   "Column(2).Width=2619"
            Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=2540"
            Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=66064"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=24540316"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=900"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=820"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=74257"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(37)=   "Column(3)._MinWidth=24540316"
            Splits(0)._ColumnProps(38)=   "Column(4).Width=1111"
            Splits(0)._ColumnProps(39)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._WidthInPix=1032"
            Splits(0)._ColumnProps(41)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(42)=   "Column(4)._ColStyle=74258"
            Splits(0)._ColumnProps(43)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(44)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(45)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(46)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(47)=   "Column(5).Width=1746"
            Splits(0)._ColumnProps(48)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._WidthInPix=1667"
            Splits(0)._ColumnProps(50)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(51)=   "Column(5)._ColStyle=74258"
            Splits(0)._ColumnProps(52)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(53)=   "Column(5).FetchStyle=1"
            Splits(0)._ColumnProps(54)=   "Column(5).AllowFocus=0"
            Splits(0)._ColumnProps(55)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(56)=   "Column(6).Width=873"
            Splits(0)._ColumnProps(57)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(58)=   "Column(6)._WidthInPix=794"
            Splits(0)._ColumnProps(59)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(60)=   "Column(6).AllowSizing=0"
            Splits(0)._ColumnProps(61)=   "Column(6)._ColStyle=66066"
            Splits(0)._ColumnProps(62)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(63)=   "Column(6).FetchStyle=1"
            Splits(0)._ColumnProps(64)=   "Column(6).AllowFocus=0"
            Splits(0)._ColumnProps(65)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(66)=   "Column(7).Width=635"
            Splits(0)._ColumnProps(67)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(68)=   "Column(7)._WidthInPix=556"
            Splits(0)._ColumnProps(69)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(70)=   "Column(7).AllowSizing=0"
            Splits(0)._ColumnProps(71)=   "Column(7)._ColStyle=66064"
            Splits(0)._ColumnProps(72)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(73)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(74)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(75)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(76)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(77)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(78)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(79)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(80)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(81)=   "Column(8)._ColStyle=66064"
            Splits(0)._ColumnProps(82)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(83)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(84)=   "Column(8).AllowFocus=0"
            Splits(0)._ColumnProps(85)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(86)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(87)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(88)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(89)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(90)=   "Column(9).AllowSizing=0"
            Splits(0)._ColumnProps(91)=   "Column(9)._ColStyle=66064"
            Splits(0)._ColumnProps(92)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(93)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(94)=   "Column(9).AllowFocus=0"
            Splits(0)._ColumnProps(95)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(96)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(97)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(98)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(99)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(100)=   "Column(10).AllowSizing=0"
            Splits(0)._ColumnProps(101)=   "Column(10)._ColStyle=66064"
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
            Splits(0)._ColumnProps(112)=   "Column(11)._ColStyle=66064"
            Splits(0)._ColumnProps(113)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(114)=   "Column(11).WrapText=1"
            Splits(0)._ColumnProps(115)=   "Column(11).AllowFocus=0"
            Splits(0)._ColumnProps(116)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(117)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(118)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(119)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(120)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(121)=   "Column(12).AllowSizing=0"
            Splits(0)._ColumnProps(122)=   "Column(12)._ColStyle=66064"
            Splits(0)._ColumnProps(123)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(124)=   "Column(12).WrapText=1"
            Splits(0)._ColumnProps(125)=   "Column(12).AllowFocus=0"
            Splits(0)._ColumnProps(126)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(127)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(128)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(129)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(130)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(131)=   "Column(13).AllowSizing=0"
            Splits(0)._ColumnProps(132)=   "Column(13)._ColStyle=66064"
            Splits(0)._ColumnProps(133)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(134)=   "Column(13).WrapText=1"
            Splits(0)._ColumnProps(135)=   "Column(13).AllowFocus=0"
            Splits(0)._ColumnProps(136)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(137)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(138)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(139)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(140)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(141)=   "Column(14).AllowSizing=0"
            Splits(0)._ColumnProps(142)=   "Column(14)._ColStyle=66064"
            Splits(0)._ColumnProps(143)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(144)=   "Column(14).WrapText=1"
            Splits(0)._ColumnProps(145)=   "Column(14).AllowFocus=0"
            Splits(0)._ColumnProps(146)=   "Column(14).Order=15"
            Splits(0)._ColumnProps(147)=   "Column(15).Width=2725"
            Splits(0)._ColumnProps(148)=   "Column(15).DividerColor=0"
            Splits(0)._ColumnProps(149)=   "Column(15)._WidthInPix=2646"
            Splits(0)._ColumnProps(150)=   "Column(15)._EditAlways=0"
            Splits(0)._ColumnProps(151)=   "Column(15).AllowSizing=0"
            Splits(0)._ColumnProps(152)=   "Column(15)._ColStyle=66064"
            Splits(0)._ColumnProps(153)=   "Column(15).Visible=0"
            Splits(0)._ColumnProps(154)=   "Column(15).FetchStyle=1"
            Splits(0)._ColumnProps(155)=   "Column(15).AllowFocus=0"
            Splits(0)._ColumnProps(156)=   "Column(15).Order=16"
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
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.wraptext=-1"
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
            _StyleDefs(61)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1,.wraptext=0"
            _StyleDefs(62)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
            _StyleDefs(63)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
            _StyleDefs(64)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
            _StyleDefs(65)  =   "Splits(0).Columns(7).Style:id=32,.parent=43"
            _StyleDefs(66)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=44"
            _StyleDefs(67)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=45"
            _StyleDefs(68)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=47"
            _StyleDefs(69)  =   "Splits(0).Columns(8).Style:id=74,.parent=43"
            _StyleDefs(70)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=44"
            _StyleDefs(71)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=45"
            _StyleDefs(72)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=47"
            _StyleDefs(73)  =   "Splits(0).Columns(9).Style:id=78,.parent=43"
            _StyleDefs(74)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=44"
            _StyleDefs(75)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=45"
            _StyleDefs(76)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=47"
            _StyleDefs(77)  =   "Splits(0).Columns(10).Style:id=16,.parent=43"
            _StyleDefs(78)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(11).Style:id=62,.parent=43"
            _StyleDefs(82)  =   "Splits(0).Columns(11).HeadingStyle:id=59,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(11).FooterStyle:id=60,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(11).EditorStyle:id=61,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(12).Style:id=66,.parent=43"
            _StyleDefs(86)  =   "Splits(0).Columns(12).HeadingStyle:id=63,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(12).FooterStyle:id=64,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(12).EditorStyle:id=65,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(13).Style:id=70,.parent=43"
            _StyleDefs(90)  =   "Splits(0).Columns(13).HeadingStyle:id=67,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(13).FooterStyle:id=68,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(13).EditorStyle:id=69,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(14).Style:id=82,.parent=43"
            _StyleDefs(94)  =   "Splits(0).Columns(14).HeadingStyle:id=79,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(14).FooterStyle:id=80,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(14).EditorStyle:id=81,.parent=47"
            _StyleDefs(97)  =   "Splits(0).Columns(15).Style:id=98,.parent=43,.wraptext=0"
            _StyleDefs(98)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=44"
            _StyleDefs(99)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=45"
            _StyleDefs(100) =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=47"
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
      Begin VB.Label LblHistorico 
         Caption         =   "Histórico:"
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
         TabIndex        =   48
         Top             =   4800
         Width           =   1215
      End
      Begin VB.Label LblNumdoc 
         BackColor       =   &H80000009&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Label1"
         Height          =   315
         Left            =   1920
         TabIndex        =   44
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label LblDesCrDestino 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblDEsCrDestino"
         Height          =   315
         Left            =   3240
         TabIndex        =   4
         Top             =   600
         Width           =   5835
      End
      Begin VB.Label LblCodCrDestino 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblCodCrDestino"
         Height          =   315
         Left            =   1920
         TabIndex        =   3
         Top             =   600
         Width           =   1200
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         Height          =   315
         Left            =   7950
         TabIndex        =   8
         Top             =   960
         Width           =   1125
      End
      Begin VB.Label LblVlTotal 
         Alignment       =   1  'Right Justify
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
         Height          =   225
         Left            =   6840
         TabIndex        =   7
         Top             =   1005
         Width           =   1095
      End
      Begin VB.Label LblDtDevolucao 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data do Inventário:"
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
         TabIndex        =   5
         Top             =   1005
         Width           =   1665
      End
      Begin VB.Label LblCrDestino 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Centro de Custo:"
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
         TabIndex        =   2
         Top             =   645
         Width           =   1440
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
         Left            =   240
         TabIndex        =   1
         Top             =   300
         Width           =   1575
      End
   End
End
Attribute VB_Name = "FrmInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Public XFT_ESTOQUEENTRADA   As String
Public XFT_ESTOQUESAIDA     As String
Dim XFL_CODINVENTARIO       As Long         'ARMAZENA A CHAVE
Dim VFX_ITENS               As New XArray   'ARMAZENA OS ITENS DA DEVOLUCAO
Dim XFT_ITENSMATERIAIS      As String       'ARMAZENA TIPO DE MOVIMENTO - I- INCLUSÃO, A- ALTERACAO
Dim XFD_ULTMOVI             As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFL_CODENTRADASAIDA     As Long         'CODIGO DE ENTRADA
Dim XFF_MENORNORMAL         As Double       'armazenar o menor saldo NORMAL do material da data do movimento até a atual
Dim XFF_MENORDOADO          As Double       'armazenar o menor saldo DOADO do material da data do movimento até a atual
Dim XFF_MENORCONSIGNADO     As Double       'armazenar o menor saldo CONSIGNADO do material da data do movimento até a atual
Dim XFD_DATENTRADA          As Date             'DATA DA ENTRADA
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro

Private Enum COLUNASGRID
    CodMaterial = 0
    NomeGenerico = 1
    Natureza = 2
    UnidadeFornecimento = 3
    qtd = 4
    ValorUnitario = 5
    ValorIPI = 6
    CodFabricante = 7
    CodEstoque = 8
    CodReduzido = 9
    SITUACAO = 10
    PercIPI = 11
    CodItem = 12
    CodCategoria = 13
    NatItem = 14
    ListaAF = 15
End Enum


Private Sub CboMaterial_Change()
    Dim XLO_CUSTOMEDIO  As Object
    Dim XLO_CATEGORIA   As Object
    Dim XLT_SQL As String
        If CboMaterial.Text <> "" Then
    
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
        
        'unidades de Fornecimento
        XFT_UNIITEM = ""
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDadosNV DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
        Call CboUnidadeFornecimento_Change
        
        'CUSTO MEDIO
        XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & ", " & CStr(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value) & ", " & CStr(PCodEmpresa)
        SubQOpenRecordset XLO_CUSTOMEDIO, XLT_SQL, Estatico
        If Not XLO_CUSTOMEDIO.EOF Then

            If CDbl(XLO_CUSTOMEDIO!CustoMedio) <> 0 Then
                TxtVlCustomedio.Text = CDbl(XLO_CUSTOMEDIO!CustoMedio)
                TxtVlCustomedio.Enabled = False
            
            ElseIf CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) = 0 Then
                MsgBox "Não há saldo desse material na data solicitada. Informe o valor do custo médio do material manualmente", vbInformation, "ATENÇÃO"
                                
                TxtVlCustomedio.Text = ""
                TxtVlCustomedio.Enabled = True
                TxtVlCustomedio.SetFocus
            ElseIf CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) > 0 Then
                MsgBox "Ocorreu um erro com o cálculo do custo médio do material " & mskCodMaterial.Text & ". Entre em contato com o suporte. Essa operação foi cancelada. Se você estava inserindo inventário do material " & mskCodMaterial.Text & " em conjunto com outros materiais, não insira o material " & mskCodMaterial.Text & " no ajuste e você poderá continuar a operação", vbCritical, "ATENÇÃO"
                XLO_CUSTOMEDIO.Close
                Set XLO_CUSTOMEDIO = Nothing
                Exit Sub
            End If
        Else
            MsgBox "Não há saldo desse material na data solicitada. Informe o valor do custo médio do material manualmente", vbInformation, "ATENÇÃO"
            TxtVlCustomedio.Text = ""
            TxtVlCustomedio.Enabled = True
            TxtVlCustomedio.SetFocus
        End If
        XLO_CUSTOMEDIO.Close
        Set XLO_CUSTOMEDIO = Nothing
       
        'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLO_CATEGORIA.Fields("cate_cd_UltNivel")
        
        XLO_CATEGORIA.Close
        Set XLO_CATEGORIA = Nothing
        
        
        Call CboNatureza_LostFocus
    Else
        SubAjustaPainelCategoria "", pCategoriaNivel
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        CboUnidadeFornecimento.BoundText = ""
        TxtVlCustomedio.Text = 0
        TxtVlQuantidade.Text = 0
    End If
End Sub

Private Sub CboNatureza_LostFocus()
    Dim XLO_CATEGORIA   As Object
    Dim XLF_SALDOATUAL As Double
    Dim XLF_SALDODIA As Double
    Dim XLI_NATITEM     As Integer
    Dim XLO_ITENS As Object
    Dim XLF_ITEMNORMAL       As Double
    Dim XLF_ITEMDOADO        As Double
    Dim XLF_ITEMCONSIGNADO   As Double
    
    'SELECIONA A NATUREZA
    Select Case CboNatureza.ListIndex
        Case 0
            XLI_NATITEM = 1
        Case 1
            XLI_NATITEM = 2
        Case 2
            XLI_NATITEM = 3
    End Select
    
    If CboNatureza.Text <> "" And CboMaterial.Text <> "" Then

        'Pegar o saldo disponível para este material nesta data
        
        XFF_MENORNORMAL = 0
        XFF_MENORDOADO = 0
        XFF_MENORCONSIGNADO = 0
        LblSaldoTotal.Caption = FunValMenorSaldo( _
                                    XFT_CODALMOXARIFADO, _
                                    DatMateriais.Recordset!mate_cd_Reduzido.Value, _
                                    XLI_NATITEM, _
                                    DtpDTMovimento.Value, _
                                    XFF_MENORNORMAL, _
                                    XFF_MENORDOADO, _
                                    XFF_MENORCONSIGNADO)
        
        If XFT_ITENSMATERIAIS = "A" And XInserir = "A" Then
            If TDBGrid1.Columns("Situacao").Value <> "I" Then
                'ENTRADA
                If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
                    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & Chave & _
                              " AND mate_cd_Reduzido = " & TDBGrid1.Columns("CodReduzido").Value
                    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
                    Do While Not XLO_ITENS.EOF
                        Select Case FunNulo(XLO_ITENS!iten_cd_NaturezaItem.Value)
                            Case "N"
                                XLF_ITEMNORMAL = FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value)
                            Case "D"
                                XLF_ITEMDOADO = FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value)
                            Case "C"
                                XLF_ITEMCONSIGNADO = FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value)
                        End Select
                        XLO_ITENS.MoveNext
                    Loop
                    XLO_ITENS.Close
                    Select Case XLI_NATITEM
                        Case 1
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) - XLF_ITEMNORMAL
                        Case 2
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) - XLF_ITEMDOADO
                        Case 3
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) - XLF_ITEMCONSIGNADO
                    End Select
                'SAIDA
                Else
                    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_ordem = " & Str(Chave) & _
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
                    
                    Select Case XLI_NATITEM
                        Case 1
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) + XLF_ITEMNORMAL
                        Case 2
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) + XLF_ITEMDOADO
                        Case 3
                            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) + XLF_ITEMCONSIGNADO
                    End Select
                End If
            End If
        End If
        LblSaldoTotal.Caption = FunFormtCasaDesc(LblSaldoTotal.Caption, 0)

'habilita campos
        If CDbl(LblSaldoTotal.Caption) > 0 Or XFT_ESTOQUEENTRADA = "0" Then
            LblSaldo.Enabled = True
            LblSaldoTotal.Enabled = True
            LblUnidade.Enabled = True
            CboUnidadeFornecimento.Enabled = True
            LblQuantidade.Enabled = True
            TxtVlQuantidade.Enabled = True
            LblVlUnitario.Enabled = True
            'LblValorUnitario.Enabled = True
            CmdConfirmarItem.Enabled = True
        Else
            LblSaldo.Enabled = False
            LblSaldoTotal.Enabled = False
            LblUnidade.Enabled = False
            CboUnidadeFornecimento.Enabled = False
            LblQuantidade.Enabled = False
            TxtVlQuantidade.Enabled = False
            LblVlUnitario.Enabled = False
            'LblValorUnitario.Enabled = False
            CmdConfirmarItem.Enabled = False
        End If
    Else
        LblSaldo.Enabled = False
        LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
        LblSaldoTotal.Enabled = False
        LblUnidade.Enabled = False
        CboUnidadeFornecimento.Enabled = False
        LblQuantidade.Enabled = False
        LblVlUnitario.Enabled = False
        'LblValorUnitario.Enabled = False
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
                If XLF_QTNOVA > 0 Then
                    XLF_FATOR = XLF_QTNOVA / 1
                Else
                    XLF_FATOR = 1
                End If
            End If
            If TxtVlCustomedio.Text <> "" Then
                TxtVlCustomedio.Text = CDbl(TxtVlCustomedio.Text) / XLF_FATOR
            Else
            TxtVlCustomedio.Text = "0"
            TxtVlCustomedio.Text = CDbl(TxtVlCustomedio.Text) / XLF_FATOR
            End If
            
            '16/07/10 TxtVlCustomedio.Text = CDbl(TxtVlCustomedio.Text) / XLF_FATOR
            TxtVlCustomedio.Text = FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
            LblSaldoTotal.Caption = CDbl(LblSaldoTotal.Caption) * XLF_FATOR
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
        TxtVlCustomedio.Text = 0
        TxtVlQuantidade.Text = 0
        Select Case TDBGrid1.Columns("NatItem").Value
            Case "N"
                CboNatureza.ListIndex = 0
            Case "D"
                CboNatureza.ListIndex = 1
            Case "C"
                CboNatureza.ListIndex = 2
        End Select
        CboNatureza.Enabled = False
        CboMaterial.Text = ""
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Value
        CboMaterial.Enabled = False
        mskCodMaterial.Enabled = False
        LblCodMaterial.Enabled = False
        cmdLimpaMaterial.Enabled = False
        XFT_UNIITEM = TDBGrid1.Columns("Un. Forn").Value
        CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
        For XGI_INDICE = 0 To LblCategoria.UBound - 1
            LblCategoria(XGI_INDICE).Enabled = False
        Next
        TxtVlCustomedio.Text = FunFormtCasaDesc(FunNuloVal(TDBGrid1.Columns("Vl Unit.").Value), 0)
        TxtVlQuantidade.Text = FunFormtCasaDesc(FunNuloVal(TDBGrid1.Columns("Qtd.").Value), 0)
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdRetornar.Enabled = False
        TxtVlQuantidade.SetFocus
    End If
End Sub

Private Sub CmdConfirmarItem_Click()
    Dim XLT_Natureza    As String
    Dim XLT_NATITEM     As String
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    
    'SELECIONA A NATUREZA
    Select Case CboNatureza.ListIndex
        Case 0
            XLT_Natureza = "Comprado"
            XLT_NATITEM = "N"
        Case 1
            XLT_Natureza = "Doado"
            XLT_NATITEM = "D"
        Case 2
            XLT_Natureza = "Consignado"
            XLT_NATITEM = "C"
    End Select
    
    'verifica informações dos Itens
    mskCodMaterial.PromptInclude = False
    If Len(Trim((mskCodMaterial.Text))) = 0 Then
        MsgBox "O Material é Obrigatório", vbCritical + vbApplicationModal, "ATENÇÃO"
        mskCodMaterial.PromptInclude = True
        mskCodMaterial.SetFocus
        Exit Sub
    End If
    mskCodMaterial.PromptInclude = True
    
    'quantidade
    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
        MsgBox "A Quantidade é Obrigatória", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlQuantidade.Text) Then
        MsgBox "Quantidade deve ser um Valor Númerico", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlQuantidade.Text) = 0 Then
        MsgBox "A Quantidade tem de Ser maior que 0 (Zero)", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    'Checar para Saida
    If CDbl(TxtVlQuantidade.Text) > CDbl(Trim(LblSaldoTotal.Caption)) And XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        MsgBox "A Quantidade não pode ser Superior ao Saldo do Material", vbCritical, "ATENÇÃO"
        TxtVlQuantidade.SetFocus
        Exit Sub
    End If
    
    'valor unitario
    If Len(Trim(TxtVlCustomedio.Text)) = 0 Then
        MsgBox "O Valor Unitário é Obrigatória", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(TxtVlCustomedio.Text) Then
        MsgBox "O Valor Unitário deve ser um Valor Númerico", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    If CDbl(TxtVlCustomedio.Text) = 0 Then
        MsgBox "O Valor Unitário tem de Ser maior que 0 (Zero)", vbCritical + vbApplicationModal, "ATENÇÃO"
        TxtVlCustomedio.SetFocus
        Exit Sub
    End If
    
    'verifica se item ja cadastrado
    If XFT_ITENSMATERIAIS = "I" Then
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) = FunNulo(DatMateriais.Recordset.Fields("mate_cd_Reduzido")) And _
               VFX_ITENS(XGI_INDICE, 2) = FunNulo(CboNatureza.Text) And _
               VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
                MsgBox "Item Já Cadastrado", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
        Next
    End If
    If CboNatureza.ListIndex = -1 Then
        MsgBox "A Natureza do Item é Obrigatória", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If

'===================================================================================================
'CHECA SALDO DO MATERIAL para alteração de entrada
    If XInserir = "A" And XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
        If CDbl(TxtVlQuantidade.Text) + CDbl(Trim(LblSaldoTotal.Caption)) < 0 And XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
            MsgBox "O valor não pode ser alterado, pois irá gerar um saldo negativo", vbCritical, "ATENÇÃO"
            TxtVlQuantidade.SetFocus
            Exit Sub
        End If
        
'        XLF_QTDNORMAL = 0
'        XLF_QTDDOADO = 0
'        XLF_QTDCONSIGNADO = 0
'        If XLT_NATITEM = "C" Then
'            XLF_QTDCONSIGNADO = CDbl(TxtVlQuantidade.Text)
'        ElseIf XLT_NATITEM = "D" Then
'            XLF_QTDDOADO = CDbl(TxtVlQuantidade.Text)
'        Else
'            XLF_QTDNORMAL = CDbl(TxtVlQuantidade.Text)
'        End If
'        If funChecaSaldo("E", _
'                         DtpDTMovimento.Value, _
'                         DtpDTMovimento.Value, _
'                         XFT_CODALMOXARIFADO, _
'                         CLng(Chave), _
'                         TDBGrid1.Columns("Cod. Material"), _
'                         TDBGrid1.Columns("Nome Generico"), _
'                         TDBGrid1.Columns("Un. Forn"), _
'                         TDBGrid1.Columns("CodReduzido"), _
'                         XLF_QTDNORMAL, _
'                         XLF_QTDDOADO, _
'                         XLF_QTDCONSIGNADO) Then
'            TxtVlQuantidade.SetFocus
'            Exit Sub
'        End If
    End If
'===================================================================================================
    
    'grava
    If XFT_ITENSMATERIAIS = "I" Then
        subInsereRegistroVetor Array( _
            Format(DatMateriais.Recordset!mate_cd_Reduzido, "00000") & "-" & DatMateriais.Recordset!mate_nr_Digito, _
            FunNulo(DatMateriais.Recordset!mate_tx_NomeGenerico), _
            XLT_Natureza, _
            CboUnidadeFornecimento.BoundText, _
            FunFormtCasaDesc(TxtVlQuantidade.Text, 0), _
            FunFormtCasaDesc(TxtVlCustomedio.Text, 0), _
            0, _
            0, _
            FunNulo(DatMateriais.Recordset!mate_cd_Estoque), _
            FunNulo(DatMateriais.Recordset!mate_cd_Reduzido), _
            XFT_ITENSMATERIAIS, _
            0, _
            "", _
            FunNulo(DatMateriais.Recordset.Fields("cate_cd_Categoria")), _
            XLT_NATITEM, _
            ""), _
            VFX_ITENS, TDBGrid1
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        VFX_ITENS(TDBGrid1.row, 3) = CboUnidadeFornecimento.BoundText
        VFX_ITENS(TDBGrid1.row, 4) = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        VFX_ITENS(TDBGrid1.row, 5) = FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
        VFX_ITENS(TDBGrid1.row, 10) = XFT_ITENSMATERIAIS
        TDBGrid1.ReBind
    End If
    Call subAtualizaVlTotal
    PanCadItem.Enabled = False
    PanCadItem.Visible = False
    fraDevolucao.Enabled = True
    CmdGravar.Enabled = True
    CmdRetornar.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    TDBGrid1.SetFocus
End Sub

Private Sub CmdExcluir_Click()
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    
    On Error GoTo ErroExcluir
    If VFX_ITENS(0, 0) <> Empty Then
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
        '===================================================================================================
            If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
            'CHECA SALDO DO MATERIAL
                If XInserir = "A" Then
                    XLF_QTDNORMAL = 0
                    XLF_QTDDOADO = 0
                    XLF_QTDCONSIGNADO = 0
                    If TDBGrid1.Columns("Natureza") = "Consignado" Then
                        XLF_QTDCONSIGNADO = CDbl(TDBGrid1.Columns("Qtd."))
                    ElseIf TDBGrid1.Columns("Natureza") = "Doado" Then
                        XLF_QTDDOADO = CDbl(TDBGrid1.Columns("Qtd."))
                    Else
                        XLF_QTDNORMAL = CDbl(TDBGrid1.Columns("Qtd."))
                    End If
                    If funChecaSaldo("*E", _
                                     DtpDTMovimento.Value, _
                                     DtpDTMovimento.Value, _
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
            End If
            '===================================================================================================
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
                    If VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorIPI) = TDBGrid1.Columns("CodReduzido") And _
                       VFX_ITENS(XGI_INDICE, 2) = TDBGrid1.Columns("Natureza") And _
                       VFX_ITENS(XGI_INDICE, COLUNASGRID.CodEstoque) <> "E" Then
                        MsgBox "Já Existe um Item Cadadastra com Este material, Ele não pode ser Recuperado", vbInformation + vbOKOnly, "ATENÇÃO"
                        Exit Sub
                    End If
                End If
            Next
            '===================================================================================================
            'SAIDA DE MATERIAL
            If XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
                'CHECA SALDO PARA POSSIBILITAR RECUPERAÇÃO DO CONSUMO
                XLF_QTDNORMAL = 0
                XLF_QTDDOADO = 0
                XLF_QTDCONSIGNADO = 0
                If TDBGrid1.Columns("Natureza") = "Consignado" Then
                    XLF_QTDCONSIGNADO = CDbl(TDBGrid1.Columns("Qtd."))
                ElseIf TDBGrid1.Columns("Natureza") = "Doado" Then
                    XLF_QTDDOADO = CDbl(TDBGrid1.Columns("Qtd."))
                Else
                    XLF_QTDNORMAL = CDbl(TDBGrid1.Columns("Qtd."))
                End If
                If funChecaSaldo("S", _
                                 DtpDTMovimento.Value, _
                                 DtpDTMovimento.Value, _
                                 XFT_CODALMOXARIFADO, _
                                 CLng(Chave), _
                                 VFX_ITENS(XGI_INDICE, COLUNASGRID.CodMaterial), _
                                 VFX_ITENS(XGI_INDICE, COLUNASGRID.NomeGenerico), _
                                 VFX_ITENS(XGI_INDICE, 2), _
                                 VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorIPI), _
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
        Call subAtualizaVlTotal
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
    CboNatureza.ListIndex = 0
    CboNatureza.Enabled = True
    CboUnidadeFornecimento.BoundText = ""
    LblSaldoTotal.Caption = FunFormtCasaDesc("0", 0)
    TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
    TxtVlCustomedio.Text = FunFormtCasaDesc("0", 0)
    fraDevolucao.Enabled = False
    CmdGravar.Enabled = False
    CmdRetornar.Enabled = False
    mskCodMaterial.SetFocus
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
    Dim XLD_DATALIMITE      As Date
    Dim XLB_CHECAR          As Boolean
    Dim XLT_TIPO            As String
    Dim XLL_CODREDUZIDO     As Long
'CHECA SALDO DO MATERIAL
'ENTRADA
    XFB_CHECASALDO = True
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    XLB_CHECAR = False
    If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" And XInserir = "A" Then
        XLB_CHECAR = True
        If XFD_DATENTRADA > DtpDTMovimento.Value Then
            XLD_DATALIMITE = DtpDTMovimento.Value
        Else
            XLD_DATALIMITE = XFD_DATENTRADA
        End If
        XLT_TIPO = "E"
    End If
    If XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        XLB_CHECAR = True
        XLD_DATALIMITE = DtpDTMovimento.Value
        XLT_TIPO = "S"
    End If
    If XLB_CHECAR Then
        XLL_CODREDUZIDO = 0
        XLF_QTDNORMAL = 0
        XLF_QTDDOADO = 0
        XLF_QTDCONSIGNADO = 0
        
        
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
                
                '===================================================================================================
                If XLL_CODREDUZIDO = 0 Then
                    XLL_CODREDUZIDO = CLng(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido))
                End If
                If VFX_ITENS(XGI_INDICE, 2) = "Consignado" Then
                    XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)
                ElseIf VFX_ITENS(XGI_INDICE, 2) = "Doado" Then
                    XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)
                Else
                    XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)
                End If
                If XLL_CODREDUZIDO <> CLng(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)) Or XGI_INDICE = VFX_ITENS.UpperBound(1) Then
                    If funChecaSaldo(XLT_TIPO, _
                                     XLD_DATALIMITE, _
                                     DtpDTMovimento.Value, _
                                     XFT_CODALMOXARIFADO, _
                                     CLng(Chave), _
                                     VFX_ITENS(XGI_INDICE, COLUNASGRID.CodMaterial), _
                                     VFX_ITENS(XGI_INDICE, COLUNASGRID.NomeGenerico), _
                                     VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), _
                                     VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
                                     XLF_QTDNORMAL, _
                                     XLF_QTDDOADO, _
                                     XLF_QTDCONSIGNADO) Then
                        XFB_CHECASALDO = False
                        Exit Sub
                    End If
                    XLF_QTDNORMAL = 0
                    XLF_QTDDOADO = 0
                    XLF_QTDCONSIGNADO = 0
                    XLL_CODREDUZIDO = CLng(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido))
                End If
            End If
        Next
    End If
End Sub


'Carregando Formulario
Private Sub Form_Load()
        
'VARIAVEIS
    Dim XLO_ULTMOVI As ADODB.Recordset
    
    Set Formulario = FrmInventario
    
    'seleciona dados do almoxarifado
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    SubQOpenRecordset XLO_ULTMOVI, XGT_SQL, Estatico
    LblCodCrDestino.Caption = XLO_ULTMOVI.Fields("cere_cd_Estruturado").Value
    LblDesCrDestino.Caption = XLO_ULTMOVI.Fields("cere_tx_Descricao")
    LblCodCrDestino.Enabled = False
    LblDesCrDestino.Enabled = False
    XLO_ULTMOVI.Close
            
    'MATERIAIS - combo
    XGT_SQL = "SELECT * FROM ConsESTMateriaisComboInv "
    XGT_SQL = XGT_SQL & " WHERE slma_bl_inventario='S' AND cere_cd_Pcr='" & _
    XFT_CODALMOXARIFADO & "' ORDER BY mate_tx_NomeGenerico"
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico

    'PREPARA PAINEL INFORMATIVO DO MATERIAL
    'Valores padrão
    PanCadItem.Height = 2220
    PanCadItem.Top = 1635
    PanCategoria.Height = 540
    LblNatureza.Top = 765
    CboNatureza.Top = 720
    LblUnidade.Top = 1132
    CboUnidadeFornecimento.Top = 1080
    LblVlUnitario.Top = 1132
    TxtVlCustomedio.Top = 1080
    LblQuantidade.Top = 765
    TxtVlQuantidade.Top = 720
    LblSaldo.Top = 1530
    LblSaldoTotal.Top = 1455
    CmdConfirmarItem.Top = 1680
    CmdSairItem.Top = 1680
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
    LblSaldo.Top = LblSaldo.Top + (pCategoriaNivel * 300)
    LblSaldoTotal.Top = LblSaldoTotal.Top + (pCategoriaNivel * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
    CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)
    
    'PEGA ULTIMA ENTRADA/SAIDA
    If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
        FrmInventario.Caption = FrmInventario.Caption & " - Entrada"
        XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
                  XFT_CODALMOXARIFADO & "' AND enma_cd_NaturezaDocumento='" & _
                  XFT_ESTOQUEENTRADA & "' ORDER BY enma_dt_Entrada DESC"
        SubQOpenRecordset XLO_ULTMOVI, XGT_SQL, Estatico
        If Not XLO_ULTMOVI.EOF Then
            XFD_ULTMOVI = XLO_ULTMOVI.Fields("enma_dt_Entrada")
        Else
            XFD_ULTMOVI = Date
        End If
        XLO_ULTMOVI.Close
    ElseIf XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        FrmInventario.Caption = FrmInventario.Caption & " - Saída"
        XGT_SQL = "SELECT * FROM ConsESTSaidaMaterial WHERE CrOrigem='" & _
                  XFT_CODALMOXARIFADO & "' AND sama_cd_NaturezaDocumento='" & _
                  XFT_ESTOQUESAIDA & "' ORDER BY sama_dt_Saida DESC"
        SubQOpenRecordset XLO_ULTMOVI, XGT_SQL, Estatico
        If Not XLO_ULTMOVI.EOF Then
            XFD_ULTMOVI = XLO_ULTMOVI.Fields("sama_dt_Saida")
        Else
            XFD_ULTMOVI = Date
        End If
        XLO_ULTMOVI.Close
    End If
    
    If XInserir = "I" Then
        FrmInventario.Caption = FrmInventario.Caption & " - Inclusão"
        XFL_CODINVENTARIO = Chave
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        FrmInventario.Caption = FrmInventario.Caption & " - Alteração"
        XFL_CODINVENTARIO = Chave
        subPreencheCampos
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    LblNumdoc.Caption = ""
    DtpDTMovimento.Value = Date
    LblValorTotal.Caption = FormatNumber(0, 4)
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    Screen.MousePointer = vbDefault
    TxtVlCustomedio.Text = 0
    TxtVlQuantidade.Text = 0
End Sub
'preenche campos
Sub subPreencheCampos()
    'limpa grid
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
        subAlimentaEntrada
        LblSaldo.Visible = False
        LblSaldoTotal.Visible = False
    ElseIf XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        subAlimentaSaida
        LblSaldo.Visible = True
        LblSaldoTotal.Visible = True
    End If
    'DtpDTMovimento.Enabled = False
    TxtVlCustomedio.Text = 0
    TxtVlQuantidade.Text = 0
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdGravarAntigo_Click()
    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLL_CODITEM As Long
    Dim VLX_ITENS   As New XArrayDB
    Dim XLI_ITENS   As Integer
    Dim XLO_ITEM    As ADODB.Recordset

    If funChecarCampos Then Exit Sub
    Screen.MousePointer = vbHourglass

    Conexao.BeginTrans
    
    If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
        SubGravaEntrada False
    ElseIf XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        SubGravaSaida False
    End If
     
    'atualiza inventário
    XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr = '" & XFT_CODALMOXARIFADO & "'"
    
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
         
        XLO_ITEM.Filter = "mate_cd_Reduzido = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) = "N" Then
            
            If XLO_ITEM.Fields("slma_vl_InventarioNormal") <> _
            FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
            VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) Then
            
                XLO_ITEM.Fields("slma_vl_InventarioNormal") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
            End If
        End If
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) = "D" Then
            If XLO_ITEM.Fields("slma_vl_InventarioDoacao") <> _
            FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
            VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) Then
                XLO_ITEM.Fields("slma_vl_InventarioDoacao") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
                                                              VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
            End If
        ElseIf VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) = "C" Then
            If XLO_ITEM.Fields("slma_vl_InventarioConsignacao") <> _
            FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
            VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) Then
                XLO_ITEM.Fields("slma_vl_InventarioConsignacao") = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), _
                                                                VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
            End If
        End If
        XLO_ITEM.Fields("slma_dt_Inventario") = DtpDTMovimento.Value
        If XLO_ITEM.Fields("slma_vl_CustoMedioNacional") = 0 Then
            XLO_ITEM.Fields("slma_vl_CustoMedioNacional") = FunNuloVal(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
        End If
        XLO_ITEM.Update
    Next
    XLO_ITEM.Close
    Set XLO_ITEM = Nothing
    
    'atualiza saldo do material e Custo Medio
    If XInserir = "I" Then
        If DtpDTMovimento.Value >= XFD_ULTMOVI Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
            If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
                SubInclusaoSalCMEntrada XFT_ESTOQUEENTRADA, LblValorTotal.Caption, False, _
                                 0, 0, 0, _
                                 0, 0, 0, _
                                 VFX_ITENS, XFT_CODALMOXARIFADO, DtpDTMovimento.Value
            ElseIf XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
                'XFL_CODINVENTARIO está sendo setada dentro de SubGravaSaida
                SubInclusaoSalCMSaida XFL_CODINVENTARIO, XFT_CODALMOXARIFADO
            End If
        Else 'SE DATA DE ENTREGA DIFERENTE DA ULTIMA DATA
            SubSaldoCMTotal VFX_ITENS, False, DtpDTMovimento.Value  ', XFT_CODALMOXARIFADO
        End If
    Else
        SubSaldoCMTotal VFX_ITENS, False, DtpDTMovimento.Value   ', XFT_CODALMOXARIFADO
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
    Set Formulario = FrmInventario
    Formulario.Top = 1000
    Formulario.Left = 0
    If DtpDTMovimento.Enabled Then
        DtpDTMovimento.SetFocus
    End If
End Sub
Function funProvisiona() As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLT_MENS        As String
    'TODO:COMENTAR ESSA PORRA DESSE XLB_PROVISIONA
    XLB_PROVISIONA = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(DtpDTMovimento.Value) <> "A" Then
            XLT_MENS = "Não é possível efetivar ajuste de inventário nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
        End If
    
    End If
    
    funProvisiona = XLB_PROVISIONA
End Function

'Checagem de campos
Function funChecarCampos() As Boolean
    
    funChecarCampos = True
    Screen.MousePointer = vbHourglass
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, COLUNASGRID.SITUACAO) = "E" Or VFX_ITENS(0, COLUNASGRID.CodMaterial) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Screen.MousePointer = vbDefault
            Exit Function
        End If
    End If

'CHECA SALDO DO MATERIAL
    Call DtpDTMovimento_Change
    If Not XFB_CHECASALDO Then
        Screen.MousePointer = vbDefault
        Exit Function
    End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona() Then
            Screen.MousePointer = vbDefault
            Exit Function
        End If
    End If
    
    Screen.MousePointer = vbDefault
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
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
            LblValorTotal.Caption = CDbl(LblValorTotal.Caption) + _
                                (VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd) * VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
            LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 2)
        End If
    Next
End Sub

Public Sub subAlimentaEntrada()
    'VARIAVEIS
    Dim XLT_CODMATERIAL As String
    
    'OBJETOS
    Dim XLO_ENTRADA As ADODB.Recordset
    Dim XLO_ITENS   As ADODB.Recordset
    
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
    If Not XLO_ENTRADA.EOF Then
        LblNumdoc.Caption = XLO_ENTRADA.Fields("enma_nr_NotaFiscal")
        DtpDTMovimento.Value = FunNulo(XLO_ENTRADA.Fields("enma_dt_Entrada"))
        XFD_DATENTRADA = DtpDTMovimento.Value
        LblValorTotal.Caption = FunFormtCasaDesc(FunNuloVal(XLO_ENTRADA.Fields("enma_vl_ValorMercadoria")), 2)
        
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & Chave & " ORDER BY CodReduzido"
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
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodMaterial) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, COLUNASGRID.NomeGenerico) = FunNulo(XLO_ITENS.Fields("mate_tx_NomeGenerico").Value)
                Select Case FunNulo(XLO_ITENS.Fields("iten_cd_NaturezaItem").Value)
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 2) = "Comprado"
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 2) = "Doado"
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 2) = "Consignado"
                End Select
                VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) = FunNulo(XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("iten_vl_QuantItem").Value), 0)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("iten_vl_UnitarioItem").Value), 0)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorIPI) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodFabricante) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodEstoque) = FunNulo(XLO_ITENS.Fields("mate_cd_Estoque").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) = FunNulo(XLO_ITENS.Fields("mate_cd_reduzido").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) = ""
                VFX_ITENS(XGI_INDICE, COLUNASGRID.PercIPI) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodItem) = FunNuloVal(XLO_ITENS.Fields("iten_cd_Codigo").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodCategoria) = FunNuloVal(XLO_ITENS.Fields("cate_cd_categoria").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) = FunNuloVal(XLO_ITENS.Fields("iten_cd_NaturezaItem").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ListaAF) = ""
                XLO_ITENS.MoveNext
                
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
    End If
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
    Set XLO_ITENS = Nothing
    
End Sub

Public Sub subAlimentaSaida()
    'VARIAVEIS
    Dim XLT_CODMATERIAL As String
    
    'OBJETOS
    Dim XLO_SAIDA As ADODB.Recordset
    Dim XLO_ITENS   As ADODB.Recordset
    
    XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        LblNumdoc.Caption = XLO_SAIDA.Fields("sama_nr_NotaFiscal")
        DtpDTMovimento.Value = FunNulo(XLO_SAIDA.Fields("sama_dt_Saida"))
        XFD_DATENTRADA = DtpDTMovimento.Value
        LblValorTotal.Caption = FunFormtCasaDesc(FunNuloVal(XLO_SAIDA.Fields("sama_vl_TotalSaida")), 2)
        
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & Chave & " ORDER BY CodReduzido"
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
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodMaterial) = XLT_CODMATERIAL
                VFX_ITENS(XGI_INDICE, COLUNASGRID.NomeGenerico) = FunNulo(XLO_ITENS.Fields("mate_tx_NomeGenerico").Value)
                Select Case FunNulo(XLO_ITENS.Fields("itsa_cd_NaturezaItem").Value)
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 2) = "Comprado"
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 2) = "Doado"
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 2) = "Consignado"
                End Select
                VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) = FunNulo(XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("itsa_vl_QuantSaida").Value), 0)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario) = FunFormtCasaDesc(FunNuloVal(XLO_ITENS.Fields("itsa_vl_Unitario").Value), 0)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorIPI) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodFabricante) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodEstoque) = FunNulo(XLO_ITENS.Fields("mate_cd_Estoque").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) = FunNulo(XLO_ITENS.Fields("mate_cd_reduzido").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) = ""
                VFX_ITENS(XGI_INDICE, COLUNASGRID.PercIPI) = 0
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodItem) = FunNuloVal(XLO_ITENS.Fields("itsa_cd_Codigo").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.CodCategoria) = FunNuloVal(XLO_ITENS.Fields("cate_cd_categoria").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) = FunNuloVal(XLO_ITENS.Fields("itsa_cd_NaturezaItem").Value)
                VFX_ITENS(XGI_INDICE, COLUNASGRID.ListaAF) = ""
                XLO_ITENS.MoveNext
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
    End If
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    Set XLO_ITENS = Nothing
   
End Sub

Public Sub SubGravaEntrada(Optional ByVal ComTransacao As Boolean = True)

On Error GoTo TrataErro

    'VARIAVEIS
    Dim XLL_CODITEM As Long
    
    'objeto
    Dim XLO_ENTRADA As ADODB.Recordset
    Dim XLO_ITEM    As ADODB.Recordset
    
    If ComTransacao Then
        Conexao.BeginTrans
    End If
    
    If XInserir = "I" Then
        'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem= -1"
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
        XLO_ENTRADA.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & XFL_CODINVENTARIO
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Dinamico
    End If
    'DADOS DA NOTA
    XLO_ENTRADA.Fields("enma_dt_Entrada") = DtpDTMovimento.Value
    XLO_ENTRADA.Fields("cere_cd_PcrEntrada") = XFT_CODALMOXARIFADO
    XLO_ENTRADA.Fields("cere_cd_PcrSaida") = XFT_CODALMOXARIFADO
    'VALORES
    XLO_ENTRADA.Fields("enma_vl_ValorMercadoria") = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_ENTRADA.Fields("enma_vl_Frete") = 0
    XLO_ENTRADA.Fields("enma_vl_Seguro") = 0
    XLO_ENTRADA.Fields("enma_vl_OutrasDespesas") = 0
    XLO_ENTRADA.Fields("enma_vl_Desconto") = 0
    XLO_ENTRADA.Fields("enma_vl_Ipi") = 0
    XLO_ENTRADA.Fields("enma_vl_BaseIcms") = 0
    XLO_ENTRADA.Fields("enma_vl_Icms") = 0
    XLO_ENTRADA.Fields("enma_cd_NaturezaDocumento") = XFT_ESTOQUEENTRADA
    XLO_ENTRADA.Fields("func_cd_operador") = func_cd_operador
    XLO_ENTRADA.Fields("enma_tx_PossuiAF") = "N"
    XLO_ENTRADA.Fields("enma_tx_FreteFob") = "N"
    XLO_ENTRADA.Fields("enma_tx_AplicacaoDireta") = "N"
    XLO_ENTRADA.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODINVENTARIO = XLO_ENTRADA.Fields("enma_nr_Ordem")
        Chave = XLO_ENTRADA.Fields("enma_nr_Ordem")
    End If
    If FunNulo(LblNumdoc.Caption) = "" Then
        LblNumdoc.Caption = Format(XFL_CODINVENTARIO, "0000000") & "/" & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE EntradaMateriais SET enma_nr_NotaFiscal = '" & _
              LblNumdoc.Caption & "'"
    XGT_SQL = XGT_SQL & " WHERE enma_nr_Ordem = " & XFL_CODINVENTARIO
    Conexao.Execute XGT_SQL
    

    'GRAVA ITENS
    'SELECIONA LISTA DE ITENS
    XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & _
              XFL_CODINVENTARIO
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & _
                  " AND iten_cd_NaturezaItem='" & VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & "'"
        XLO_ITEM.Filter = XGT_SQL
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
            If XLO_ITEM.RecordCount = 0 Then
                XLO_ITEM.AddNew
                XLO_ITEM.Fields("enma_nr_Ordem") = XFL_CODINVENTARIO
                XLO_ITEM.Fields("mate_cd_Reduzido") = VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)
                XLO_ITEM.Fields("iten_cd_NaturezaItem") = VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem)
            Else
                XLL_CODITEM = XLO_ITEM.Fields("iten_cd_Codigo")
            End If
            XLO_ITEM.Fields("fabr_cd_Codigo") = Null
            XLO_ITEM.Fields("unfo_cd_UnidadeFornecimento") = VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento)
            XLO_ITEM.Fields("iten_vl_UnitarioItem") = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
            XLO_ITEM.Fields("iten_vl_QuantItem") = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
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
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
    XLO_ITEM.Close
    Set XLO_ITEM = Nothing
    
    Call SubContabilizaInventario("E", _
                        XFL_CODINVENTARIO, _
                        XFT_CODALMOXARIFADO, _
                        LblNumdoc.Caption, _
                        DtpDTMovimento.Value)
                        
    If ComTransacao Then
        Conexao.CommitTrans
    End If
    Exit Sub
TrataErro:
    If ComTransacao Then
        Conexao.RollbackTrans
    End If
    funTrataErros (ComMensagem)
End Sub

Public Sub SubGravaSaida(Optional ByVal ComTransacao As Boolean = True)
On Error GoTo TrataErro

    'VARIAVEIS
    Dim XLL_CODITEM As Long
    
    'objeto
    Dim XLO_SAIDA   As ADODB.Recordset
    Dim XLO_ITEM        As ADODB.Recordset

    If ComTransacao Then
        Conexao.BeginTrans
    End If
    
    If XInserir = "I" Then
        'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODINVENTARIO
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
    'DADOS DA NOTA
    XLO_SAIDA.Fields("sama_dt_Saida") = DtpDTMovimento.Value
    XLO_SAIDA.Fields("cere_cd_PcrOrigem") = XFT_CODALMOXARIFADO
    XLO_SAIDA.Fields("cere_cd_PcrDestino") = XFT_CODALMOXARIFADO
    'VALORES
    XLO_SAIDA.Fields("sama_vl_TotalSaida") = FunNuloVal(LblValorTotal.Caption)
    XLO_SAIDA.Fields("sama_cd_NaturezaDocumento") = XFT_ESTOQUESAIDA
    XLO_SAIDA.Fields("func_cd_Operador") = func_cd_operador
    XLO_SAIDA.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODINVENTARIO = XLO_SAIDA!sama_nr_Ordem
        Chave = XLO_SAIDA!sama_nr_Ordem
    End If
    If FunNulo(LblNumdoc.Caption) = "" Then
        LblNumdoc.Caption = Format(XFL_CODINVENTARIO, "0000000") & "/" & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
              LblNumdoc.Caption & "'"
    XGT_SQL = XGT_SQL & " WHERE sama_nr_Ordem = " & XFL_CODINVENTARIO
    Conexao.Execute XGT_SQL
    
    'Conexao.CommitTrans
    XLO_SAIDA.Close

    'GRAVA ITENS
    'SELECIONA LISTA DE ITENS
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
              XFL_CODINVENTARIO
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    'Conexao.BeginTrans
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XGT_SQL = "mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & _
                  " AND itsa_cd_NaturezaItem='" & VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & "'"
        XLO_ITEM.Filter = XGT_SQL
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
            If XLO_ITEM.RecordCount = 0 Then
                XLO_ITEM.AddNew
                XLO_ITEM.Fields("sama_nr_Ordem") = XFL_CODINVENTARIO
                XLO_ITEM.Fields("mate_cd_Reduzido") = VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)
                XLO_ITEM.Fields("itsa_cd_NaturezaItem") = VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem)
            Else
                XLL_CODITEM = XLO_ITEM.Fields("itsa_cd_Codigo")
            End If
            XLO_ITEM.Fields("unfo_cd_UnidadeFornecimento") = VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento)
            XLO_ITEM.Fields("itsa_vl_Unitario") = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
            XLO_ITEM.Fields("itsa_vl_QuantSaida") = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
            XLO_ITEM.Fields("itsa_vl_CustoIndexador") = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario)) / _
                FunCotacaoMoedaPadrao(FunNuloData(DtpDTMovimento.Value, NomeSgbd), False)
            XLO_ITEM.Fields("itsa_dt_Movimento") = DtpDTMovimento.Value
            XLO_ITEM.Update
        Else
            If XLO_ITEM.RecordCount <> 0 Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
    Next
    
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    
    XLO_ITEM.Close
    Set XLO_ITEM = Nothing
    
    Call SubContabilizaInventario("S", _
                        XFL_CODINVENTARIO, _
                        XFT_CODALMOXARIFADO, _
                        LblNumdoc.Caption, _
                        DtpDTMovimento.Value)
                        

    If ComTransacao Then
        Conexao.CommitTrans
    End If
    
    
TrataErro:
    If ComTransacao Then
        Conexao.RollbackTrans
    End If
    funTrataErros (ComMensagem)

End Sub

Private Sub CmdGravar_Click()
On Error GoTo TrataErro
    
    Dim XLT_SQL As String
    
    If funChecarCampos Then Exit Sub

    Screen.MousePointer = vbHourglass
    
    Conexao.BeginTrans
    
    If XFT_ESTOQUEENTRADA = "0" And XFT_ESTOQUESAIDA = "" Then
        '#GRAVA A ENTRADA DO MATERIAL
        SubGravaEntradaTemp
        '#CONTABILIZA ENTRADA
        Call SubContabilizaInventarioCorrigida("E", XFL_CODINVENTARIO, XFT_CODALMOXARIFADO, LblNumdoc.Caption, DtpDTMovimento.Value)
    
    ElseIf XFT_ESTOQUEENTRADA = "" And XFT_ESTOQUESAIDA = "0" Then
        '#GRAVA A SAIDA DO MATERIAL
        SubGravaSaidaTemp
        '#CONTABILIZA SAIDA
        Call SubContabilizaInventarioCorrigida("S", XFL_CODINVENTARIO, XFT_CODALMOXARIFADO, LblNumdoc.Caption, DtpDTMovimento.Value)
        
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



Public Sub SubGravaSaidaTemp()

    
    Dim XLT_SQL As String
    Dim XLL_CODITEM As Long
    Dim XLO_SAIDA   As ADODB.Recordset
    
    Dim XLO_CUSTOMEDIO As New ADODB.Recordset
    Dim XLD_CUSTOMEDIO As Double
    Dim XLD_CUSTOMEDIOINDEXADO As Double
    Dim XLF_INDEXADOR As Double
    Dim XLF_SALDOFINAL As Double

    
     '#GRAVA A SAÍDA DO AJUSTE QUE EH A TABELA SAÍDAMATERIAIS
    If XInserir = "I" Then
        
        XGT_SQL = " INSERT INTO SaidaMateriais (sama_dt_Saida,cere_cd_PcrOrigem, cere_cd_PcrDestino, " & _
        " sama_vl_TotalSaida,sama_cd_NaturezaDocumento, func_cd_operador) " & _
        " VALUES ( " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & " , " & XFT_CODALMOXARIFADO & " ," & _
         XFT_CODALMOXARIFADO & " ," & FunTrataFloat(FunNuloVal(LblValorTotal.Caption)) & " , " & XFT_ESTOQUESAIDA & " , " & func_cd_operador & ")"
        
        Conexao.Execute XGT_SQL
        
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        
        XGT_SQL = " UPDATE SaidaMateriais SET sama_dt_Saida = " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & _
        " , cere_cd_PcrOrigem = " & XFT_CODALMOXARIFADO & " , cere_cd_PcrDestino =  " & XFT_CODALMOXARIFADO & _
        " , sama_vl_TotalSaida = " & FunTrataFloat(FunNuloVal(LblValorTotal.Caption)) & " ,sama_cd_NaturezaDocumento =  " & XFT_ESTOQUESAIDA & " , func_cd_operador = " & func_cd_operador & _
        " WHERE sama_nr_ordem = " & Chave
        
        Conexao.Execute XGT_SQL
    
    End If

    '#PEGA O IDENTITY GERADO
    If XInserir = "I" Then
            
        'SELECIONA O NUMERO DA SAIDA PARA ARMAZENAR NO NUMERO DA NOTA FISCAL
        SubQOpenRecordset XLO_SAIDA, "SELECT @@IDENTITY as numeroOrdem", Dinamico
            
        XFL_CODINVENTARIO = XLO_SAIDA!numeroOrdem

        Chave = XLO_SAIDA!numeroOrdem
        
        XLO_SAIDA.Close
        Set XLO_SAIDA = Nothing
        
    End If
   
    If FunNulo(LblNumdoc.Caption) = "" Then
        LblNumdoc.Caption = Format(XFL_CODINVENTARIO, "0000000") & "/" & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
              LblNumdoc.Caption & "'"
    XGT_SQL = XGT_SQL & " WHERE sama_nr_Ordem = " & XFL_CODINVENTARIO
    Conexao.Execute XGT_SQL

   
    'GRAVA ITENS
    'SELECIONA LISTA DE ITENS
    
    '#GRAVA OS ITENS DA SAIDA
    
    'Se for alteração Excluir todos os itens para essa saída e inserir novamente
    If XInserir = "A" Then
        XGT_SQL = " DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & Chave
        Conexao.Execute XGT_SQL
    End If
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
    
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
             
           
                 XGT_SQL = " INSERT INTO ItensSaida (sama_nr_Ordem,mate_cd_Reduzido, itsa_cd_NaturezaItem, " & _
                     "unfo_cd_UnidadeFornecimento,itsa_vl_Unitario, itsa_vl_QuantSaida, itsa_vl_CustoIndexador, " & _
                     "itsa_dt_Movimento) VALUES( " & XFL_CODINVENTARIO & ", " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & ",'" & _
                     VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & "','" & VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) & "', " & _
                     FunTrataFloat(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario)) & " ," & FunTrataFloat(CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & "," & _
                     FunTrataFloat((VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario)) / _
                        FunCotacaoMoedaPadrao(FunNuloData(DtpDTMovimento.Value, NomeSgbd), False)) & _
                     ", " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & ")"
                     'FunFormtCasaDesc(TxtVlCustomedio.Text, 0)
                 
                 Conexao.Execute XGT_SQL
            
'            ElseIf XInserir = "A" Then
'
'                XGT_SQL = " UPDATE ItensEntrada SET mate_cd_Reduzido = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & _
'                    ", itsa_cd_NaturezaItem= '" & VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & _
'                    "', unfo_cd_UnidadeFornecimento = '" & VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) & _
'                    "', itsa_vl_Unitario = " & CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) & _
'                    ", itsa_vl_QuantSaida = " & CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) & _
'                    ", itsa_vl_CustoIndexador = " & CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario)) / _
'                        FunCotacaoMoedaPadrao(FunNuloData(DtpDTMovimento.Value, NomeSgbd), False) & _
'                     " ,  iten_dt_Movimento = " & FunNuloData(DtpDTMovimento.Value, NomeSgbd & "") & _
'                    " WHERE enma_nr_ordem = " & Chave & " AND itsa_cd_Codigo = " & XLL_CODITEM
'
'                Conexao.Execute XGT_SQL
'
'
        End If
        
        XLF_INDEXADOR = FunCotacaoMoedaPadrao(CStr(Format(Me.DtpDTMovimento.Value, "mm/dd/yyyy")), True)
        '#GRAVA NOVO CUSTO MEDIO
        XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & ", " & CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)) & ", " & CStr(PCodEmpresa)
        SubQOpenRecordset XLO_CUSTOMEDIO, XLT_SQL, Estatico
        
        If Not XLO_CUSTOMEDIO.EOF Then
            XLD_CUSTOMEDIO = CDbl(XLO_CUSTOMEDIO!CustoMedio)
            XLD_CUSTOMEDIOINDEXADO = CDbl(XLO_CUSTOMEDIO!CustoMedio) / FunCotacaoMoedaPadrao(CStr(Format(DtpDTMovimento.Value, "mm/dd/yyyy")), True)
            XLF_SALDOFINAL = CDbl(XLO_CUSTOMEDIO!saldo)
        Else
            XLD_CUSTOMEDIO = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
            XLD_CUSTOMEDIOINDEXADO = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario) / XLF_INDEXADOR)
            XLF_SALDOFINAL = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
        End If
        XLO_CUSTOMEDIO.Close
        Set XLO_CUSTOMEDIO = Nothing
        
        '#GRAVA NOVO SALDO, DADOS DO INVENTARIO
        XLT_SQL = "UPDATE SaldoMateriais SET "
        Select Case VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem)
            Case "N"    'COMPRA
                XLT_SQL = XLT_SQL & "slma_vl_SaldoNormal = slma_vl_SaldoNormal - " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioNormal = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                
            Case "D"    'DOACAO
                XLT_SQL = XLT_SQL & "slma_vl_SaldoDoacao = slma_vl_SaldoDoacao - " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioDoacao = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
            Case "C"    'CONSIGNACAO
                XLT_SQL = XLT_SQL & "slma_vl_SaldoConsignacao = slma_vl_SaldoConsignacao - " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioConsignacao = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
        End Select
        XLF_SALDOFINAL = XLF_SALDOFINAL + FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
        
        XLT_SQL = XLT_SQL & "slma_dt_Inventario = " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & " "
        XLT_SQL = XLT_SQL & "WHERE " & _
        "cere_cd_Pcr = '" & XFT_CODALMOXARIFADO & "' AND " & _
        "mate_cd_reduzido = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)

        Conexao.Execute XLT_SQL

        XLT_SQL = "UPDATE SaldoMateriais SET slma_vl_customedionacional = " & Replace(XLD_CUSTOMEDIO, ",", ".") & ", slma_vl_customedioindexado = " & Replace(XLD_CUSTOMEDIOINDEXADO, ",", ".") & " WHERE  mate_cd_reduzido = " & CStr(CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)))
        Conexao.Execute XLT_SQL
        
        
        '#SE HOUVER MOVIMENTACOES APOS A DATA INFORMADA EM DtpDTMovimento ENTÃO DEVE-SE AJUSTAR TODOS OS VALORES UNITARIOS FUTUROS
        'OS VALORES AJUSTES SERAO:
        'PARA ENTRADA
        '   - DOACAO
        '   - TRANSFERENCIA
        '   - ENTRADA ISOLADA POR TRANSFERENCIA
        '   - AJUSTE DE ENTRADA
        'PARA SAIDA
        '   - TRANSFERENCIA
        '   - CONSUMO
        '   - AJUSTE DE SAIDA
        XLT_SQL = "EXEC sp_CorrigeLancamentosFuturos " & FunNuloData(DateAdd("D", 1, Me.DtpDTMovimento.Value), NomeSgbd) & ", " & CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)) & ", " & CStr(PCodEmpresa) & ", " & Replace(XLD_CUSTOMEDIO, ",", ".") & ", " & Replace(XLD_CUSTOMEDIOINDEXADO, ",", ".") & ", " & Replace(XLF_SALDOFINAL, ",", ".")
        Conexao.Execute XLT_SQL
    Next

    Set XLO_CUSTOMEDIO = Nothing

End Sub

Public Sub SubGravaEntradaTemp()

    Dim XLL_CODITEM As Long
    Dim XLO_ENTRADA As ADODB.Recordset
    Dim XLD_CUSTOMEDIO As Double
    Dim XLD_CUSTOMEDIOINDEXADO As Double
    Dim XLT_SQL As String
    Dim XLO_CUSTOMEDIO As New ADODB.Recordset
    Dim XLF_INDEXADOR As Double
    Dim XLF_SALDOFINAL As Double

    '#GRAVA A ENTRADA DO AJUSTE QUE EH A TABELA ENTRADAMATERIAIS
    If XInserir = "I" Then
        
        XGT_SQL = " INSERT INTO EntradaMateriais (enma_dt_Entrada,cere_cd_PcrEntrada, cere_cd_PcrSaida, " & _
        " enma_vl_ValorMercadoria,enma_vl_Frete, enma_vl_Seguro, enma_vl_OutrasDespesas, enma_vl_Desconto, " & _
        " enma_vl_Ipi,enma_vl_BaseIcms, enma_vl_Icms , enma_cd_NaturezaDocumento, func_cd_operador, " & _
        " enma_tx_PossuiAF, enma_tx_FreteFob, enma_tx_AplicacaoDireta) " & _
        " VALUES ( " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & " , " & XFT_CODALMOXARIFADO & " ," & _
         XFT_CODALMOXARIFADO & " ," & FunTrataFloat(FunNuloVal(LblValorTotal.Caption)) & ", 0 ,0, 0, 0, 0,0,0, " & _
         XFT_ESTOQUEENTRADA & ", " & func_cd_operador & ", 'N', 'N', 'N' )"
        
        Conexao.Execute XGT_SQL
        
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        
        
        XGT_SQL = " UPDATE EntradaMateriais SET enma_dt_Entrada = " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & _
        " , cere_cd_PcrEntrada = " & XFT_CODALMOXARIFADO & " , cere_cd_PcrSaida =  " & XFT_CODALMOXARIFADO & _
        " , enma_vl_ValorMercadoria = " & FunTrataFloat(FunNuloVal(LblValorTotal.Caption)) & " ,enma_vl_Frete = 0, enma_vl_Seguro= 0 " & _
        " , enma_vl_OutrasDespesas= 0, enma_vl_Desconto = 0, enma_vl_Ipi = 0,enma_vl_BaseIcms = 0 " & _
        " , enma_vl_Icms = 0, enma_cd_NaturezaDocumento =  " & XFT_ESTOQUEENTRADA & " , func_cd_operador = " & func_cd_operador & _
        ",  enma_tx_PossuiAF = 'N', enma_tx_FreteFob = 'N' , enma_tx_AplicacaoDireta = 'N' WHERE enma_nr_ordem = " & Chave
        
        Conexao.Execute XGT_SQL
    
    End If

    '#PEGA O IDENTITY GERADO
    If XInserir = "I" Then
            
        'SELECIONA O NUMERO DA SAIDA PARA ARMAZENAR NO NUMERO DA NOTA FISCAL
        SubQOpenRecordset XLO_ENTRADA, "SELECT @@IDENTITY as numeroOrdem", Dinamico
            
        XFL_CODINVENTARIO = XLO_ENTRADA!numeroOrdem

        Chave = XLO_ENTRADA!numeroOrdem
        
        XLO_ENTRADA.Close
        Set XLO_ENTRADA = Nothing
        
    End If
    If FunNulo(LblNumdoc.Caption) = "" Then
        LblNumdoc.Caption = Format(XFL_CODINVENTARIO, "0000000") & "/" & Format(DtpDTMovimento.Value, "YY")
    End If
    XGT_SQL = "UPDATE EntradaMateriais SET enma_nr_NotaFiscal = '" & _
              LblNumdoc.Caption & "'"
    XGT_SQL = XGT_SQL & " WHERE enma_nr_Ordem = " & XFL_CODINVENTARIO
    Conexao.Execute XGT_SQL
    
    '#GRAVA OS ITENS DA ENTRADA
    
    'Se for alteração Excluir todos os itens para essa entrada e inserir novamente
    If XInserir = "A" Then
        XGT_SQL = " DELETE FROM ItensEntrada WHERE enma_nr_ordem = " & Chave
        Conexao.Execute XGT_SQL
    End If
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
    
        If VFX_ITENS(XGI_INDICE, COLUNASGRID.SITUACAO) <> "E" Then
                          
                 XGT_SQL = " INSERT INTO ItensEntrada (enma_nr_Ordem,mate_cd_Reduzido, iten_cd_NaturezaItem, " & _
                     "fabr_cd_Codigo,unfo_cd_UnidadeFornecimento,iten_vl_UnitarioItem, iten_vl_QuantItem, iten_vl_PercIPI, " & _
                     "iten_tx_ListaAF, iten_dt_Movimento) VALUES( " & XFL_CODINVENTARIO & ", " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & ",'" & _
                     VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & "', Null,  '" & VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) & "', " & _
                     FunTrataFloat(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario)) & " ," & FunTrataFloat(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) & "," & _
                     " 0, '', " & FunNuloData(DtpDTMovimento.Value, NomeSgbd) & ")"
                 Conexao.Execute XGT_SQL
                
'                XGT_SQL = " UPDATE ItensEntrada SET mate_cd_Reduzido = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido) & _
'                    ", iten_cd_NaturezaItem= '" & VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem) & _
'                    "', fabr_cd_Codigo = Null, unfo_cd_UnidadeFornecimento = '" & VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento) & _
'                    "', iten_vl_UnitarioItem = " & FunTrataFloat(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) & _
'                    ", iten_vl_QuantItem = " & FunTrataFloat(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd)) & _
'                    ", iten_vl_PercIPI = 0, iten_tx_ListaAF = '',  iten_dt_Movimento = " & FunNuloData(DtpDTMovimento.Value, NomeSgbd & "") & _
'                    " WHERE enma_nr_ordem = " & Chave & " AND iten_cd_codigo = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodItem)
'                Conexao.Execute XGT_SQL
            
        End If
    
'
        XLF_INDEXADOR = FunCotacaoMoedaPadrao(CStr(Format(Me.DtpDTMovimento.Value, "mm/dd/yyyy")), True)
        '#GRAVA NOVO CUSTO MEDIO
        XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & ", " & CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)) & ", " & CStr(PCodEmpresa)
        SubQOpenRecordset XLO_CUSTOMEDIO, XLT_SQL, Estatico
        
        If Not XLO_CUSTOMEDIO.EOF Then
            XLD_CUSTOMEDIO = CDbl(XLO_CUSTOMEDIO!CustoMedio)
            XLD_CUSTOMEDIOINDEXADO = CDbl(XLO_CUSTOMEDIO!CustoMedio / XLF_INDEXADOR)
            XLF_SALDOFINAL = CDbl(XLO_CUSTOMEDIO!qtd)
        Else
            XLD_CUSTOMEDIO = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario))
            XLD_CUSTOMEDIOINDEXADO = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.ValorUnitario) / XLF_INDEXADOR)
            XLF_SALDOFINAL = CDbl(VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))
        End If
        XLO_CUSTOMEDIO.Close
        Set XLO_CUSTOMEDIO = Nothing
        
        '#GRAVA NOVO SALDO, DADOS DO INVENTARIO
        XLT_SQL = "UPDATE SaldoMateriais SET "
        Select Case VFX_ITENS(XGI_INDICE, COLUNASGRID.NatItem)
            Case "N"    'COMPRA
                XLT_SQL = XLT_SQL & "slma_vl_SaldoNormal = slma_vl_SaldoNormal + " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioNormal = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
            Case "D"    'DOACAO
                XLT_SQL = XLT_SQL & "slma_vl_SaldoDoacao = slma_vl_SaldoDoacao + " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioDoacao = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
            Case "C"    'CONSIGNACAO
                XLT_SQL = XLT_SQL & "slma_vl_SaldoConsignacao = slma_vl_SaldoConsignacao + " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
                XLT_SQL = XLT_SQL & "slma_vl_InventarioConsignacao = " & FunTrataFloat(FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido), VFX_ITENS(XGI_INDICE, COLUNASGRID.UnidadeFornecimento), VFX_ITENS(XGI_INDICE, COLUNASGRID.qtd))) & ", "
        End Select
        XLT_SQL = XLT_SQL & "slma_dt_Inventario = " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & " "
        XLT_SQL = XLT_SQL & "WHERE " & _
        "cere_cd_Pcr = '" & XFT_CODALMOXARIFADO & "' AND " & _
        "mate_cd_reduzido = " & VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)

        Conexao.Execute XLT_SQL

        XLT_SQL = "UPDATE SaldoMateriais SET slma_vl_customedionacional = " & Replace(XLD_CUSTOMEDIO, ",", ".") & ", slma_vl_customedioindexado = " & Replace(XLD_CUSTOMEDIOINDEXADO, ",", ".") & " WHERE  mate_cd_reduzido = " & CStr(CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)))
        Conexao.Execute XLT_SQL
        
        '#SE HOUVER MOVIMENTACOES APOS A DATA INFORMADA EM DtpDTMovimento ENTÃO DEVE-SE AJUSTAR TODOS OS VALORES UNITARIOS FUTUROS
        'OS VALORES AJUSTES SERAO:
        'PARA ENTRADA
        '   - DOACAO
        '   - TRANSFERENCIA
        '   - ENTRADA ISOLADA POR TRANSFERENCIA
        '   - AJUSTE DE ENTRADA
        'PARA SAIDA
        '   - TRANSFERENCIA
        '   - CONSUMO
        '   - AJUSTE DE SAIDA
        XLT_SQL = "EXEC sp_CorrigeLancamentosFuturos " & FunNuloData(DateAdd("D", 1, Me.DtpDTMovimento.Value), NomeSgbd) & ", " & CStr(VFX_ITENS(XGI_INDICE, COLUNASGRID.CodReduzido)) & ", " & CStr(PCodEmpresa) & ", " & Replace(XLD_CUSTOMEDIO, ",", ".") & ", " & Replace(XLD_CUSTOMEDIOINDEXADO, ",", ".") & ", " & XLF_SALDOFINAL
        Conexao.Execute XLT_SQL
           
    Next
End Sub

