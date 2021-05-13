VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSaidaFornecedor 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastramento de Devolução para o Fornecedor"
   ClientHeight    =   5355
   ClientLeft      =   1275
   ClientTop       =   3480
   ClientWidth     =   9495
   Icon            =   "FrmSaidaFornecedor.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5355
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel PanCadItem 
      Height          =   1980
      Left            =   645
      TabIndex        =   17
      Top             =   2745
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
         TabIndex        =   29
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
         TabIndex        =   28
         Top             =   1560
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5280
         TabIndex        =   26
         Text            =   "TxtVlQuantidadeItem"
         Top             =   720
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   18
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
            Bindings        =   "FrmSaidaFornecedor.frx":000C
            Height          =   330
            Left            =   1920
            TabIndex        =   21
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
            TabIndex        =   20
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
            TabIndex        =   22
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaidaFornecedor.frx":0027
            Picture         =   "FrmSaidaFornecedor.frx":0479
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
            TabIndex        =   19
            Top             =   165
            Width           =   750
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmSaidaFornecedor.frx":058B
         Height          =   330
         Left            =   1920
         TabIndex        =   24
         Top             =   720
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
      Begin VB.Label LblQtEntrada 
         Caption         =   "Label1"
         Height          =   330
         Left            =   1920
         TabIndex        =   60
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label LblValorIpi 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Vl. Ipi:"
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
         Left            =   4560
         TabIndex        =   59
         Top             =   1140
         Width           =   570
      End
      Begin VB.Label LblVlIpi 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblVlIpi"
         Enabled         =   0   'False
         Height          =   315
         Left            =   5280
         TabIndex        =   58
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label LblValorUnitario 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValoUnitario"
         Enabled         =   0   'False
         Height          =   315
         Left            =   1920
         TabIndex        =   44
         Top             =   1080
         Width           =   1575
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
         TabIndex        =   23
         Top             =   788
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
         Left            =   840
         TabIndex        =   27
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
         Left            =   4080
         TabIndex        =   25
         Top             =   780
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
      TabIndex        =   30
      Top             =   4935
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
      Top             =   4920
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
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
   Begin MSAdodcLib.Adodc DatNotas 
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
      Caption         =   "DatNotas"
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
      Left            =   3240
      Top             =   5880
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
   Begin MSAdodcLib.Adodc DatMateriais 
      Height          =   330
      Left            =   240
      Top             =   5880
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
   Begin Threed.SSFrame fraDevolucao 
      Height          =   4815
      Left            =   90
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
         TabIndex        =   8
         Text            =   "TxtNRequisicao"
         Top             =   1680
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   5040
         TabIndex        =   10
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   24576001
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmSaidaFornecedor.frx":05B0
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Top             =   200
         Width           =   6825
         _ExtentX        =   12039
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "focl_tx_Fantasia"
         BoundColumn     =   "focl_cd_FornCli"
         Text            =   "CboFornecedor"
      End
      Begin Threed.SSCommand CmdLimpaFornecedor 
         Height          =   315
         Left            =   8655
         TabIndex        =   3
         Top             =   200
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmSaidaFornecedor.frx":05CC
         Picture         =   "FrmSaidaFornecedor.frx":0A1E
      End
      Begin MSDataListLib.DataCombo CboNotas 
         Bindings        =   "FrmSaidaFornecedor.frx":0B30
         Height          =   315
         Left            =   1800
         TabIndex        =   5
         Top             =   600
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "NotaFiscal"
         BoundColumn     =   "NotaFiscal"
         Text            =   "CboNotas"
      End
      Begin Threed.SSCommand CmdLimpaNotas 
         Height          =   315
         Left            =   4320
         TabIndex        =   6
         Top             =   600
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmSaidaFornecedor.frx":0B47
         Picture         =   "FrmSaidaFornecedor.frx":0F99
      End
      Begin Threed.SSFrame FraItens 
         Height          =   2655
         Left            =   120
         TabIndex        =   13
         Top             =   2040
         Width           =   9015
         _Version        =   65536
         _ExtentX        =   15901
         _ExtentY        =   4683
         _StockProps     =   14
         Caption         =   " Itens Devolvidos "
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
            TabIndex        =   15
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
            TabIndex        =   16
            Top             =   600
            Width           =   1245
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   2325
            Left            =   105
            TabIndex        =   14
            Top             =   240
            Width           =   7410
            _ExtentX        =   13070
            _ExtentY        =   4101
            _LayoutType     =   4
            _RowHeight      =   41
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
            Columns(5).Caption=   "Vl Ipi"
            Columns(5).DataField=   ""
            Columns(5).NumberFormat=   "###,##0.#0"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "CodEstoque"
            Columns(6).DataField=   ""
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "CodReduzido"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "Situacao"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "CodItem"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "CodCategoria"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "QTEntrada"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "NatItem"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(13)._VlistStyle=   0
            Columns(13)._MaxComboItems=   5
            Columns(13).Caption=   "PercItemVlUnitario"
            Columns(13).DataField=   ""
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(14)._VlistStyle=   0
            Columns(14)._MaxComboItems=   5
            Columns(14).Caption=   "PercIpi"
            Columns(14).DataField=   ""
            Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(15)._VlistStyle=   0
            Columns(15)._MaxComboItems=   5
            Columns(15).Caption=   "UnidForn"
            Columns(15).DataField=   ""
            Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(16)._VlistStyle=   0
            Columns(16)._MaxComboItems=   5
            Columns(16).Caption=   "QtFornecida"
            Columns(16).DataField=   ""
            Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(17)._VlistStyle=   0
            Columns(17)._MaxComboItems=   5
            Columns(17).Caption=   "VlUnitario"
            Columns(17).DataField=   ""
            Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   18
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=18"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=4683"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=4604"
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
            Splits(0)._ColumnProps(28)=   "Column(3).Width=1640"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1561"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1057298"
            Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=1402"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1323"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1057298"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=1402"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1323"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=1049106"
            Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(50)=   "Column(5).FetchStyle=1"
            Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(52)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(56)=   "Column(6).AllowSizing=0"
            Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=1049104"
            Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(59)=   "Column(6).AllowFocus=0"
            Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(61)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(65)=   "Column(7).AllowSizing=0"
            Splits(0)._ColumnProps(66)=   "Column(7)._ColStyle=1049104"
            Splits(0)._ColumnProps(67)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(68)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(69)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(70)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(71)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(72)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(73)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(74)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(75)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(76)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(77)=   "Column(8).AllowFocus=0"
            Splits(0)._ColumnProps(78)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(79)=   "Column(8)._MinWidth=93240864"
            Splits(0)._ColumnProps(80)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(81)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(82)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(83)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(84)=   "Column(9).AllowSizing=0"
            Splits(0)._ColumnProps(85)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(86)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(87)=   "Column(9).AllowFocus=0"
            Splits(0)._ColumnProps(88)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(89)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(90)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(91)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(92)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(93)=   "Column(10).AllowSizing=0"
            Splits(0)._ColumnProps(94)=   "Column(10)._ColStyle=1049104"
            Splits(0)._ColumnProps(95)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(96)=   "Column(10).AllowFocus=0"
            Splits(0)._ColumnProps(97)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(98)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(99)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(100)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(101)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(102)=   "Column(11).AllowSizing=0"
            Splits(0)._ColumnProps(103)=   "Column(11)._ColStyle=1049104"
            Splits(0)._ColumnProps(104)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(105)=   "Column(11).AllowFocus=0"
            Splits(0)._ColumnProps(106)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(107)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(108)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(109)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(110)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(111)=   "Column(12).AllowSizing=0"
            Splits(0)._ColumnProps(112)=   "Column(12)._ColStyle=1049104"
            Splits(0)._ColumnProps(113)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(114)=   "Column(12).AllowFocus=0"
            Splits(0)._ColumnProps(115)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(116)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(117)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(118)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(119)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(120)=   "Column(13).AllowSizing=0"
            Splits(0)._ColumnProps(121)=   "Column(13)._ColStyle=1049104"
            Splits(0)._ColumnProps(122)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(123)=   "Column(13).AllowFocus=0"
            Splits(0)._ColumnProps(124)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(125)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(126)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(127)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(128)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(129)=   "Column(14).AllowSizing=0"
            Splits(0)._ColumnProps(130)=   "Column(14)._ColStyle=1049104"
            Splits(0)._ColumnProps(131)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(132)=   "Column(14).AllowFocus=0"
            Splits(0)._ColumnProps(133)=   "Column(14).Order=15"
            Splits(0)._ColumnProps(134)=   "Column(15).Width=2725"
            Splits(0)._ColumnProps(135)=   "Column(15).DividerColor=0"
            Splits(0)._ColumnProps(136)=   "Column(15)._WidthInPix=2646"
            Splits(0)._ColumnProps(137)=   "Column(15)._EditAlways=0"
            Splits(0)._ColumnProps(138)=   "Column(15).AllowSizing=0"
            Splits(0)._ColumnProps(139)=   "Column(15)._ColStyle=1049104"
            Splits(0)._ColumnProps(140)=   "Column(15).Visible=0"
            Splits(0)._ColumnProps(141)=   "Column(15).AllowFocus=0"
            Splits(0)._ColumnProps(142)=   "Column(15).Order=16"
            Splits(0)._ColumnProps(143)=   "Column(16).Width=2725"
            Splits(0)._ColumnProps(144)=   "Column(16).DividerColor=0"
            Splits(0)._ColumnProps(145)=   "Column(16)._WidthInPix=2646"
            Splits(0)._ColumnProps(146)=   "Column(16)._EditAlways=0"
            Splits(0)._ColumnProps(147)=   "Column(16).AllowSizing=0"
            Splits(0)._ColumnProps(148)=   "Column(16)._ColStyle=1049104"
            Splits(0)._ColumnProps(149)=   "Column(16).Visible=0"
            Splits(0)._ColumnProps(150)=   "Column(16).AllowFocus=0"
            Splits(0)._ColumnProps(151)=   "Column(16).Order=17"
            Splits(0)._ColumnProps(152)=   "Column(17).Width=2725"
            Splits(0)._ColumnProps(153)=   "Column(17).DividerColor=0"
            Splits(0)._ColumnProps(154)=   "Column(17)._WidthInPix=2646"
            Splits(0)._ColumnProps(155)=   "Column(17)._EditAlways=0"
            Splits(0)._ColumnProps(156)=   "Column(17).AllowSizing=0"
            Splits(0)._ColumnProps(157)=   "Column(17)._ColStyle=1049104"
            Splits(0)._ColumnProps(158)=   "Column(17).Visible=0"
            Splits(0)._ColumnProps(159)=   "Column(17).AllowFocus=0"
            Splits(0)._ColumnProps(160)=   "Column(17).Order=18"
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
            _StyleDefs(53)  =   "Splits(0).Columns(5).Style:id=28,.parent=43,.alignment=1"
            _StyleDefs(54)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=44"
            _StyleDefs(55)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=45"
            _StyleDefs(56)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=47"
            _StyleDefs(57)  =   "Splits(0).Columns(6).Style:id=74,.parent=43,.wraptext=0"
            _StyleDefs(58)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=44"
            _StyleDefs(59)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=45"
            _StyleDefs(60)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=47"
            _StyleDefs(61)  =   "Splits(0).Columns(7).Style:id=78,.parent=43,.wraptext=0"
            _StyleDefs(62)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=44"
            _StyleDefs(63)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=45"
            _StyleDefs(64)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=47"
            _StyleDefs(65)  =   "Splits(0).Columns(8).Style:id=16,.parent=43,.wraptext=0"
            _StyleDefs(66)  =   "Splits(0).Columns(8).HeadingStyle:id=13,.parent=44"
            _StyleDefs(67)  =   "Splits(0).Columns(8).FooterStyle:id=14,.parent=45"
            _StyleDefs(68)  =   "Splits(0).Columns(8).EditorStyle:id=15,.parent=47"
            _StyleDefs(69)  =   "Splits(0).Columns(9).Style:id=66,.parent=43,.wraptext=0"
            _StyleDefs(70)  =   "Splits(0).Columns(9).HeadingStyle:id=63,.parent=44"
            _StyleDefs(71)  =   "Splits(0).Columns(9).FooterStyle:id=64,.parent=45"
            _StyleDefs(72)  =   "Splits(0).Columns(9).EditorStyle:id=65,.parent=47"
            _StyleDefs(73)  =   "Splits(0).Columns(10).Style:id=70,.parent=43,.wraptext=0"
            _StyleDefs(74)  =   "Splits(0).Columns(10).HeadingStyle:id=67,.parent=44"
            _StyleDefs(75)  =   "Splits(0).Columns(10).FooterStyle:id=68,.parent=45"
            _StyleDefs(76)  =   "Splits(0).Columns(10).EditorStyle:id=69,.parent=47"
            _StyleDefs(77)  =   "Splits(0).Columns(11).Style:id=102,.parent=43,.wraptext=0"
            _StyleDefs(78)  =   "Splits(0).Columns(11).HeadingStyle:id=99,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(11).FooterStyle:id=100,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(11).EditorStyle:id=101,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(12).Style:id=32,.parent=43,.wraptext=0"
            _StyleDefs(82)  =   "Splits(0).Columns(12).HeadingStyle:id=29,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(12).FooterStyle:id=30,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(12).EditorStyle:id=31,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(13).Style:id=58,.parent=43,.wraptext=0"
            _StyleDefs(86)  =   "Splits(0).Columns(13).HeadingStyle:id=55,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(13).FooterStyle:id=56,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(13).EditorStyle:id=57,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(14).Style:id=62,.parent=43,.wraptext=0"
            _StyleDefs(90)  =   "Splits(0).Columns(14).HeadingStyle:id=59,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(14).FooterStyle:id=60,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(14).EditorStyle:id=61,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(15).Style:id=82,.parent=43,.wraptext=0"
            _StyleDefs(94)  =   "Splits(0).Columns(15).HeadingStyle:id=79,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(15).FooterStyle:id=80,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(15).EditorStyle:id=81,.parent=47"
            _StyleDefs(97)  =   "Splits(0).Columns(16).Style:id=98,.parent=43,.wraptext=0"
            _StyleDefs(98)  =   "Splits(0).Columns(16).HeadingStyle:id=95,.parent=44"
            _StyleDefs(99)  =   "Splits(0).Columns(16).FooterStyle:id=96,.parent=45"
            _StyleDefs(100) =   "Splits(0).Columns(16).EditorStyle:id=97,.parent=47"
            _StyleDefs(101) =   "Splits(0).Columns(17).Style:id=106,.parent=43,.wraptext=0"
            _StyleDefs(102) =   "Splits(0).Columns(17).HeadingStyle:id=103,.parent=44"
            _StyleDefs(103) =   "Splits(0).Columns(17).FooterStyle:id=104,.parent=45"
            _StyleDefs(104) =   "Splits(0).Columns(17).EditorStyle:id=105,.parent=47"
            _StyleDefs(105) =   "Named:id=33:Normal"
            _StyleDefs(106) =   ":id=33,.parent=0"
            _StyleDefs(107) =   "Named:id=34:Heading"
            _StyleDefs(108) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(109) =   ":id=34,.wraptext=-1"
            _StyleDefs(110) =   "Named:id=35:Footing"
            _StyleDefs(111) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(112) =   "Named:id=36:Selected"
            _StyleDefs(113) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(114) =   "Named:id=37:Caption"
            _StyleDefs(115) =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(116) =   "Named:id=38:HighlightRow"
            _StyleDefs(117) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(118) =   "Named:id=39:EvenRow"
            _StyleDefs(119) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(120) =   "Named:id=40:OddRow"
            _StyleDefs(121) =   ":id=40,.parent=33"
            _StyleDefs(122) =   "Named:id=41:RecordSelector"
            _StyleDefs(123) =   ":id=41,.parent=34"
            _StyleDefs(124) =   "Named:id=42:FilterBar"
            _StyleDefs(125) =   ":id=42,.parent=33"
         End
         Begin VB.Label LblExcluido 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Item Excluido"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7740
            TabIndex        =   45
            Top             =   2250
            Width           =   975
         End
      End
      Begin VB.Label LblNFFinan 
         Caption         =   "Label1"
         Height          =   255
         Left            =   5040
         TabIndex        =   61
         Top             =   600
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label LblIpi 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblIpi"
         Height          =   315
         Index           =   1
         Left            =   7920
         TabIndex        =   57
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblDescontos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblDescontos"
         Height          =   315
         Index           =   1
         Left            =   5040
         TabIndex        =   56
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblOutrasDespesas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblOutrasDespesas"
         Height          =   315
         Index           =   1
         Left            =   1800
         TabIndex        =   55
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label LblIpi 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Valor do Ipi:"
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
         Left            =   6795
         TabIndex        =   54
         Top             =   1380
         Width           =   1050
      End
      Begin VB.Label LblSeguro 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblSeguro"
         Height          =   315
         Index           =   1
         Left            =   7920
         TabIndex        =   53
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label LblFrete 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblFrete"
         Height          =   315
         Index           =   1
         Left            =   5040
         TabIndex        =   52
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label LblVlMercadoria 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblVlMercadoria"
         Height          =   315
         Index           =   1
         Left            =   1800
         TabIndex        =   51
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label LblOutrasDespesas 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   0
         Left            =   225
         TabIndex        =   50
         Top             =   1380
         Width           =   1515
      End
      Begin VB.Label LblSeguro 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Seguro:"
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
         Left            =   7170
         TabIndex        =   49
         Top             =   1020
         Width           =   675
      End
      Begin VB.Label LblVlMercadoria 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Vl. Mercadoria:"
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
         Left            =   435
         TabIndex        =   48
         Top             =   1020
         Width           =   1305
      End
      Begin VB.Label LblDescontos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Descontos"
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
         Left            =   4020
         TabIndex        =   47
         Top             =   1380
         Width           =   915
      End
      Begin VB.Label LblFrete 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Frete"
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
         Left            =   4485
         TabIndex        =   46
         Top             =   1020
         Width           =   450
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LblValorTotal"
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   7920
         TabIndex        =   12
         Top             =   1680
         Width           =   1200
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
         Left            =   6840
         TabIndex        =   11
         Top             =   1740
         Width           =   1005
      End
      Begin VB.Label LblDtSaida 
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
         Left            =   3210
         TabIndex        =   9
         Top             =   1740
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
         TabIndex        =   7
         Top             =   1740
         Width           =   1560
      End
      Begin VB.Label LblFornecedor 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Left            =   705
         TabIndex        =   1
         Top             =   255
         Width           =   1035
      End
      Begin VB.Label LblNF 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Nota Fiscal:"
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
         Left            =   705
         TabIndex        =   4
         Top             =   660
         Width           =   1035
      End
   End
End
Attribute VB_Name = "FrmSaidaFornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public XFT_CODALMOXARIFADO  As String       'ARMAZENA O CODIGO DO ALMOXARIFADO
Dim XFD_ULTIMASAIDA         As Date         'ARMAZENA O ULTIMO MOVIMENTO
Dim XFL_CODSAIDA            As Long         'ARMAZENA A CHAVE
Dim VFX_ITENS               As New XArrayDB 'ARMAZENA OS ITENS DA DEVOLUCAO
Dim XFT_UNIITEM             As String       'ARMAZENA A UNIDADE DE FORNECIMENTO/PADRAO
Dim XFL_ENTRADA             As Long         'CODIGO DA ENTRADA
Public Function funValorUnitario(XLI_INDICE As Integer, _
                                 VLX_ITENS As XArrayDB, _
                                 XLI_RESULTADO As Integer) As Double
'PARAMETROS
    'XLI_INDICE     => INDICE
    'VLX_ITENS      => VETOR
    'XLI_RESULTADO  => QUAL O TIPO DE RESULTADO: 0 - VALOR UNITARIO,  1- PERCENTUAL DE COMPROMETIMENTO
    
'VARIAVEIS
    Dim XLF_VLNOTAIPI   As Double
    Dim XLF_VLTOTNOTA   As Double
    Dim XLF_VLUNITEMMOV As Double
    Dim XLF_VLQTITEMMOV As Double
    Dim XLF_VLIPITEMMOV As Double
    Dim XLF_VLITEMMOV   As Double
    Dim XLF_PCITEMMOV   As Double
    Dim XLF_VLUNITITEM  As Double

'CALCULO DO VL MERC + VL IPI DA NOTA
    XLF_VLNOTAIPI = CDbl(LblVlMercadoria(1).Caption) + CDbl(LblIpi(1).Caption)
    
'CALCULO DO VALOR TOTAL DA NOTA
    XLF_VLTOTNOTA = (CDbl(LblVlMercadoria(1).Caption) + CDbl(LblFrete(1).Caption) + _
                     CDbl(LblSeguro(1).Caption) + CDbl(LblOutrasDespesas(1).Caption) + _
                     CDbl(LblIpi(1).Caption)) - CDbl(LblDescontos(1).Caption)
'VALOR UNITARIO INFORMADO
    XLF_VLUNITEMMOV = VLX_ITENS(XLI_INDICE, 17)
'QUANTIDADE FORNECIDA
    XLF_VLQTITEMMOV = VLX_ITENS(XGI_INDICE, 16)
    
'PERCENTUAL DO IPI INFORMADO
    XLF_VLIPITEMMOV = VLX_ITENS(XLI_INDICE, 14)
    
'CALCULOS
    XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) * _
                            (XLF_VLIPITEMMOV / 100))
    XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
    XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
    If XLI_RESULTADO = 0 Then
        funValorUnitario = XLF_VLUNITITEM
    Else
        funValorUnitario = XLF_PCITEMMOV
    End If
End Function

Private Sub CboMaterial_Change()
    Dim XLO_CATEGORIA   As Object
    If CboMaterial.Text <> "" Then
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value

        'unidades de Fornecimento
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDados DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_unidadefornecimento
        
        'CATEGORIA
        XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_Categoria=" & DatMateriais.Recordset.Fields("cate_cd_Categoria")
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLO_CATEGORIA.Fields("cate_cd_UltNivel")
        XLO_CATEGORIA.Close
        
'        'CUSTOM MEDIO
'        If XFT_ITENSMATERIAIS <> "A" Then
'            If CDbl(Trim(LblNovoNormal.Caption)) = 0 And _
'               CDbl(Trim(LblNovoDoacao.Caption)) = 0 And _
'               CDbl(Trim(LblNovoConsignacao.Caption)) = 0 Then
'                LblSaldoTotal.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                    DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 4, DtpDTMovimento.Value)
'                LblSaldoTotal.Caption = FunFormtCasaDesc(LblSaldoTotal.Caption, 0)
'                LblNormal.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                    DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 1, DtpDTMovimento.Value)
'                LblDoacao.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                    DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 2, DtpDTMovimento.Value)
'                LblConsignacao.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                    DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 3, DtpDTMovimento.Value)
'            End If
'            LblNovoNormal.Caption = 0
'            LblNovoDoacao.Caption = 0
'            LblNovoConsignacao.Caption = 0
'            LblValorUnitario.Caption = FunFormtCasaDesc(FunNuloVal( _
'                FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 5, DtpDTMovimento.Value)), 0)
'            LblVlUnitIdexado.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, _
'                DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, 6, DtpDTMovimento.Value)
'        End If

    Else
        SubAjustaPainelCategoria "", pCategoriaNivel
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
        CboUnidadeFornecimento.BoundText = ""
        LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
        TxtVlQuantidade.Text = FunFormtCasaDesc("0", 0)
    End If
End Sub
Private Sub CboUnidadeFornecimento_Change()
'VARIAVEIS
    Dim XLF_QTATUAL As Double
    Dim XLF_QTNOVA  As Double
    Dim XLF_FATOR   As Double
    
'CONVERTE UNIDADE
    If FunNulo(CboUnidadeFornecimento.Text) <> "" Then
        If CboUnidadeFornecimento.Text <> XFT_UNIITEM Then
            XLF_QTATUAL = TxtVlQuantidade.Text
            If XLF_QTATUAL <> 0 Then
                XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                             FunNuloVal(TxtVlQuantidade.Text), _
                             XFT_UNIITEM, CboUnidadeFornecimento.Text)
                TxtVlQuantidade.Text = CDbl(XLF_QTNOVA)
                TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
                XLF_FATOR = XLF_QTNOVA / XLF_QTATUAL
                
                XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                             FunNuloVal(LblQtEntrada.Caption), _
                             XFT_UNIITEM, CboUnidadeFornecimento.Text)
                LblQtEntrada.Caption = XLF_QTNOVA
            Else
                If FunNulo(XFT_UNIITEM) = "" Then
                    XFT_UNIITEM = CboUnidadeFornecimento.Text
                End If
                XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                            "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                XLF_FATOR = XLF_QTNOVA / 1
                XLF_QTNOVA = FunConverteUnForn(CboMaterial.BoundText, _
                            "1", XFT_UNIITEM, CboUnidadeFornecimento.Text)
                LblQtEntrada.Caption = XLF_QTNOVA
            End If
            LblValorUnitario.Caption = CDbl(LblValorUnitario.Caption) / XLF_FATOR
            LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)
            LblVlIpi.Caption = CDbl(LblValorUnitario.Caption) * _
                                CDbl(TxtVlQuantidade.Text) * _
                                TDBGrid1.Columns(14).Value / 100
            LblVlIpi.Caption = FunFormtCasaDesc(LblVlIpi.Caption, 0)
        End If
        XFT_UNIITEM = CboUnidadeFornecimento.Text
    End If
End Sub
Private Sub CmdAlterar_Click()
    If VFX_ITENS(0, 0) <> Empty Then
        TDBGrid1.Enabled = False
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        TxtVlQuantidade.Text = 0
        LblValorUnitario.Caption = 0
        LblVlIpi.Caption = 0
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido =" & _
                  TDBGrid1.Columns("CodReduzido").Value & " ORDER BY mate_tx_NomeGenerico"
        subConectarControleDados DatMateriais, XGT_SQL, Estatico
        CboMaterial.Text = ""
        XFT_UNIITEM = ""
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
        LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)
        LblVlIpi.Caption = CDbl(TDBGrid1.Columns("Vl Ipi").Value)
        LblVlIpi.Caption = FunFormtCasaDesc(LblVlIpi.Caption, 0)
        TxtVlQuantidade.Text = CDbl(TDBGrid1.Columns("Qtd.").Value)
        TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        LblQtEntrada.Caption = CDbl(TDBGrid1.Columns("Qtfornecida"))
        fraDevolucao.Enabled = False
        CmdGravar.Enabled = False
        CmdRetornar.Enabled = False
        TxtVlQuantidade.SetFocus
    End If
End Sub
Private Sub CmdConfirmarItem_Click()
'VARIAVEIS
    Dim XLT_NATUREZA As String

    'verifica informações dos Itens
    'QUANTIDADE
    If FunObrigatorioTXT(TxtVlQuantidade, "A Quantidade é Obrigatória") Then Exit Sub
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
    If CDbl(TxtVlQuantidade.Text) > CDbl(LblQtEntrada.Caption) Then
        If TDBGrid1.Columns("NatItem") <> "C" Then
            MsgBox "A Quantidade não pode ser Superior a Quantidade de Entrada", vbCritical, "ATENÇÃO"
            TxtVlQuantidade.SetFocus
            Exit Sub
        Else
            MsgBox "A Quantidade não pode ser Superior a Fatura", vbCritical, "ATENÇÃO"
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
    'GRAVA NO GRID
    TDBGrid1.Columns(2) = CboUnidadeFornecimento.BoundText
    TDBGrid1.Columns(3) = CDbl(TxtVlQuantidade.Text)
    TDBGrid1.Columns(4) = CDbl(LblValorUnitario.Caption)
    TDBGrid1.Columns(5) = CDbl(LblVlIpi.Caption)
    TDBGrid1.Columns(16) = CDbl(LblQtEntrada.Caption)
    TDBGrid1.Columns(8) = "A"
    TDBGrid1.Update
    TDBGrid1.ReBind
'FECHA ALTERAÇÃO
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
Private Sub CboNotas_Change()
    If CboNotas.Text <> "" Then
        DatNotas.Recordset.Bookmark = CboNotas.SelectedItem
        LblVlMercadoria(0).Enabled = True
        LblVlMercadoria(1).Caption = FunFormtCasaDesc(0, 2)
        LblVlMercadoria(1).Enabled = True
        LblFrete(0).Enabled = True
        LblFrete(1).Caption = FunFormtCasaDesc(0, 2)
        LblFrete(1).Enabled = True
        LblSeguro(0).Enabled = True
        LblSeguro(1).Caption = FunFormtCasaDesc(0, 2)
        LblSeguro(1).Enabled = True
        LblOutrasDespesas(0).Enabled = True
        LblOutrasDespesas(1).Caption = FunFormtCasaDesc(0, 2)
        LblOutrasDespesas(1).Enabled = True
        LblDescontos(0).Enabled = True
        LblDescontos(1).Caption = FunFormtCasaDesc(0, 2)
        LblDescontos(1).Enabled = True
        LblIpi(0).Enabled = True
        LblIpi(1).Caption = FunFormtCasaDesc(0, 2)
        LblIpi(1).Enabled = True
        LblRequisicao.Enabled = True
        TxtNRequisicao.Enabled = True
        TxtNRequisicao.Text = ""
        LblDtSaida.Enabled = True
        DtpDTMovimento.Enabled = True
        DtpDTMovimento.Value = Date
        LblVlTotal.Enabled = True
        LblValorTotal.Enabled = True
        LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
        SubAlimentaItensEntrada XInserir
    Else
        LblVlMercadoria(0).Enabled = False
        LblVlMercadoria(1).Caption = FunFormtCasaDesc(0, 2)
        LblVlMercadoria(1).Enabled = False
        LblFrete(0).Enabled = False
        LblFrete(1).Caption = FunFormtCasaDesc(0, 2)
        LblFrete(1).Enabled = False
        LblSeguro(0).Enabled = False
        LblSeguro(1).Caption = FunFormtCasaDesc(0, 2)
        LblSeguro(1).Enabled = False
        LblOutrasDespesas(0).Enabled = False
        LblOutrasDespesas(1).Caption = FunFormtCasaDesc(0, 2)
        LblOutrasDespesas(1).Enabled = False
        LblDescontos(0).Enabled = False
        LblDescontos(1).Caption = FunFormtCasaDesc(0, 2)
        LblDescontos(1).Enabled = False
        LblIpi(0).Enabled = False
        LblIpi(1).Caption = FunFormtCasaDesc(0, 2)
        LblIpi(1).Enabled = False
        LblRequisicao.Enabled = False
        TxtNRequisicao.Enabled = False
        TxtNRequisicao.Text = ""
        LblDtSaida.Enabled = False
        DtpDTMovimento.Enabled = False
        DtpDTMovimento.Value = Date
        LblVlTotal.Enabled = False
        LblValorTotal.Enabled = False
        LblValorTotal.Caption = FunFormtCasaDesc(0, 2)
        VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
        VFX_ITENS.Clear
        Set TDBGrid1.Array = VFX_ITENS
        TDBGrid1.ReBind
        FraItens.Enabled = False
        TDBGrid1.Enabled = False
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
    End If
End Sub
Private Sub CmdLimpaFornecedor_Click()
    CboFornecedor.BoundText = ""
End Sub
Private Sub CmdLimpaNotas_Click()
    CboNotas.BoundText = ""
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
' gravação de registro
Private Sub CmdGravar_Click()
'    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLO_SAIDA           As ADODB.Recordset
    Dim XLO_ITEM            As ADODB.Recordset
    Dim XLO_DEVOLUCAO       As ADODB.Recordset
    Dim XLO_FINANCEIRO      As ADODB.Recordset
    Dim XLT_NATITEM         As String
    Dim XLL_CODITEM         As Long
    Dim VLX_ITENS           As New XArray
    Dim XLO_CONSIGNACAO     As ADODB.Recordset
    Dim XLL_CODCONSIGNA     As Long
    Dim XLF_ENTCONSIGNA     As Double
    Dim XLF_SAICONSIGNA     As Double
    Dim XLF_NOVENTCONSIG    As Double
    Dim XLT_DISTRIBUICAO    As String
    Dim XLT_CONTABILIDADE   As String
    Dim XLT_FATURA          As Integer
    
    If funChecarCampos Then Exit Sub

    Screen.MousePointer = vbHourglass

    Conexao.BeginTrans

    If XInserir = "I" Then
    'Abre o banco de Dados
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
    'Os campos que só serão gravados uma vez podem ser colocados aqui
    'DADOS DA NOTA
        XLO_SAIDA!sama_dt_Saida = DtpDTMovimento.Value
        XLO_SAIDA!cere_cd_PcrOrigem = XFT_CODALMOXARIFADO
        XLO_SAIDA!focl_cd_FornCli = DatFornecedor.Recordset!focl_cd_FornCli
        XLO_SAIDA!sama_nr_NotaFiscal = DatNotas.Recordset!enma_nr_NotaFiscal
        XLO_SAIDA!sama_nr_Serie = DatNotas.Recordset!enma_nr_Serie
        XLO_SAIDA!sama_nr_Requisicao = FunNulo(TxtNRequisicao.Text)
        XLO_SAIDA!enma_nr_Ordem = XFL_ENTRADA
    Else    'Alteração
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
    'VALORES
    XLO_SAIDA!sama_vl_TotalSaida = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_SAIDA!sama_cd_NaturezaDocumento = "2"
    XLO_SAIDA!func_cd_operador = func_cd_operador
    XLO_SAIDA.Update
    
    'Colocar esta condição se precisar setar o registro criado _
     por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODSAIDA = XLO_SAIDA!sama_nr_Ordem
        Chave = XFL_CODSAIDA
    End If
    XLO_SAIDA.Close

'GRAVA ITENS
    XGT_SQL = "SELECT * FROM ItensSaida "
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Dinamico
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 8) <> "E" Then
            XLT_NATITEM = VFX_ITENS(XGI_INDICE, 12)
            XGT_SQL = " sama_nr_Ordem = " & XFL_CODSAIDA & _
                      " AND Mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 7) & _
                      " AND itsa_cd_NaturezaItem='" & XLT_NATITEM & "'"
            XLO_ITEM.Filter = XGT_SQL
            If XLO_ITEM.EOF Then
                XLO_ITEM.AddNew
                XLO_ITEM!sama_nr_Ordem = XFL_CODSAIDA
                XLO_ITEM!mate_cd_Reduzido = VFX_ITENS(XGI_INDICE, 7)
                XLO_ITEM!itsa_cd_NaturezaItem = XLT_NATITEM
                XLO_ITEM!itsa_cd_Movestoque = FunPegaGuardaUltimo("E")
            Else
                XLL_CODITEM = XLO_ITEM!itsa_cd_Codigo
            End If
            XLO_ITEM!unfo_cd_unidadefornecimento = VFX_ITENS(XGI_INDICE, 2)
            XLO_ITEM!itsa_vl_Unitario = CDbl(VFX_ITENS(XGI_INDICE, 4))
            XLO_ITEM!itsa_vl_QuantSaida = CDbl(VFX_ITENS(XGI_INDICE, 3))
            XLO_ITEM!itsa_vl_CustoIndexador = 0
            XLO_ITEM!itsa_dt_Movimento = DtpDTMovimento.Value
            XLO_ITEM.Update
        Else
            XLT_NATITEM = VFX_ITENS(XGI_INDICE, 12)
            XGT_SQL = " sama_nr_Ordem = " & XFL_CODSAIDA & _
                      " AND Mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 7) & _
                      " AND itsa_cd_NaturezaItem='" & XLT_NATITEM & "'"
            XLO_ITEM.Filter = XGT_SQL
            If Not XLO_ITEM.EOF Then
                XLO_ITEM.Delete
                XLO_ITEM.Update
            End If
        End If
        XLO_ITEM.Close
        XLO_ITEM.Open
    Next
    XLO_ITEM.Close
    
'grava financeiro
    If XGB_PQUALIFIN Then
        If FunNulo(LblNFFinan.Caption) <> "" Then
            'ABRE FINANCEIRO
'            XLT_FATURA = ""
            XGT_SQL = "SELECT * FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & _
            LblNFFinan.Caption
            SubQOpenRecordset XLO_FINANCEIRO, XGT_SQL, Estatico
            If Not XLO_FINANCEIRO.EOF Then
'               XLT_FATURA = XLO_FINANCEIRO!nofi_nr_fatura
                XLT_CONTABILIDADE = FunNulo(XLO_FINANCEIRO!nofi_tx_contabil)
                XLT_DISTRIBUICAO = FunNulo(XLO_FINANCEIRO!nofi_tx_distribuir)
                
                'abre tabela de devolução
                XGT_SQL = "SELECT * FROM NotaFiscalDevolucao WHERE sama_nr_Ordem=" & _
                XFL_CODSAIDA & " AND nofi_cd_notafiscal=" & LblNFFinan.Caption
                SubQOpenRecordset XLO_DEVOLUCAO, XGT_SQL, Dinamico
                If XLO_DEVOLUCAO.EOF Then
                    XLO_DEVOLUCAO.AddNew
                    XLO_DEVOLUCAO!sama_nr_Ordem = XFL_CODSAIDA
                    XLO_DEVOLUCAO!nofi_cd_notafiscal = LblNFFinan.Caption
                End If
                XLO_DEVOLUCAO!nfde_tx_contabil = IIf(FunNulo(XLT_CONTABILIDADE) = "", "N", "S")
                XLO_DEVOLUCAO!nfde_tx_Distribuicao = IIf(FunNulo(XLT_DISTRIBUICAO) = "", "N", "S")
                XLO_DEVOLUCAO!nfde_vl_Valor = CDbl(FunNuloVal(LblValorTotal.Caption))
                XLO_DEVOLUCAO.Update
                XLO_DEVOLUCAO.Close
            End If
            XLO_FINANCEIRO.Close
        End If
    End If
    
'ATUALIZA SAIDA DE MATERIAIS CONSIGNADOS
    XGT_SQL = "SELECT * FROM consignacoes "
    SubQOpenRecordset XLO_CONSIGNACAO, XGT_SQL, Estatico
    
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 8) <> "E" Then
            'seleciona consignacao
            XLO_CONSIGNACAO.Filter = "focl_cd_fornCli= " & DatFornecedor.Recordset!focl_cd_FornCli & _
                " AND enma_nr_ordem = " & XFL_ENTRADA & " AND mate_cd_reduzido = " & _
                VFX_ITENS(XGI_INDICE, 7) & " AND iten_cd_codigo=" & VFX_ITENS(XGI_INDICE, 9)
            If Not XLO_CONSIGNACAO.EOF Then
                'pega o codigo da consignacao
                XLL_CODCONSIGNA = XLO_CONSIGNACAO!cons_nr_Ordem
                'pega a qt de entrada
                XLF_ENTCONSIGNA = XLO_CONSIGNACAO!cons_vl_QuantEntrada
                'PEGA A QT DE SAIDA
                XLF_SAICONSIGNA = FunConverteUnContrPadrao(VFX_ITENS(XGI_INDICE, 7), _
                        VFX_ITENS(XGI_INDICE, 2), VFX_ITENS(XGI_INDICE, 3))
                'PEGA A NOVA QT DE ENTRADA
                XLF_NOVENTCONSIG = XLF_ENTCONSIGNA - XLF_SAICONSIGNA
                'ATUALIZA CONSIGNAÇÃO
                XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantEntrada = " & _
                    XLF_NOVENTCONSIG & " WHERE mate_cd_Reduzido = " & _
                    VFX_ITENS(XGI_INDICE, 7) & " AND focl_cd_FornCli=" & _
                    DatFornecedor.Recordset!focl_cd_FornCli & " AND iten_cd_Codigo=" & _
                    VFX_ITENS(XGI_INDICE, 9) & " AND enma_nr_Ordem=" & _
                    XFL_ENTRADA
                Conexao.Execute XGT_SQL
            End If
        End If
    Next
    XLO_CONSIGNACAO.Close
    
'ARMAZENA OS ITENS NA ARRAY, CASO SEJA EFETUADO O CALCULO RETROATIVO
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XFL_CODSAIDA
    SubQOpenRecordset XLO_ITEM, XGT_SQL, Estatico
    VLX_ITENS.ReDim 0, XLO_ITEM.RecordCount - 1, 0, 14
    XGI_INDICE = -1
    Do While Not XLO_ITEM.EOF
        XGI_INDICE = XGI_INDICE + 1
        XLL_CODITEM = XLO_ITEM!mate_cd_Reduzido
        XLT_NATITEM = XLO_ITEM!itsa_cd_NaturezaItem
        VLX_ITENS(XGI_INDICE, 9) = XLL_CODITEM
        VLX_ITENS(XGI_INDICE, 14) = XLT_NATITEM
        XLO_ITEM.MoveNext
    Loop

'atualiza saldo do material e Custo Medio
    SubSaldoCMTotal VLX_ITENS
    
'finaliza gravação no banco
    Conexao.CommitTrans
    Screen.MousePointer = vbDefault

    Unload Formulario

    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Screen.MousePointer = vbDefault
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
'variaveis
    Dim XLO_SALDO As ADODB.Recordset
    Dim XLF_SALDO As Double
    
    funChecarCampos = True
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 7) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If
    If DtpDTMovimento.Value > Date Then
        MsgBox "A " & Left(LblDtSaida.Caption, Len(LblDtSaida.Caption) - 1) & _
        " Não pode ser Superior a Data Corrente", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    'verifica se existe cotação do indexador para a data
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function
    
    'verifica se foi informado o n da requisicao
    If FunObrigatorioTXT(TxtNRequisicao, "É Obrigatório informa o N.º da Requisição") Then Exit Function
    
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
            SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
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
Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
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
'    Dim XLF_SALDO       As Double
'    Dim XLF_SALDOTOTAL  As Double
'    If Len(Trim(TxtVlQuantidade.Text)) = 0 Then
'        TxtVlQuantidade.Text = 0
'    Else
'        If IsNumeric(TxtVlQuantidade.Text) Then
'            TxtVlQuantidade.Text = TxtVlQuantidade.Text
'            'distribuição pela natureza
'            XLF_SALDOTOTAL = CDbl(Trim(LblNormal.Caption)) + CDbl(Trim(LblDoacao.Caption)) + CDbl(Trim(LblConsignacao.Caption))
'            If CDbl(TxtVlQuantidade.Text) <= CDbl(XLF_SALDOTOTAL) Then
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
'            Else
'                MsgBox "A Quantidade Solicita não pode ser Superior ao Saldo", vbCritical, "ATENÇÃO"
'                'TxtVlQuantidade.SetFocus
'            End If
'        Else
'            TxtVlQuantidade.Text = 0
'        End If
'    End If
'    TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
End Sub
Public Sub subAtualizaVlTotal()
    LblVlMercadoria(1).Caption = 0
    LblIpi(1).Caption = 0
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 8) <> "E" Then
            Debug.Print LblVlMercadoria(1).Caption, LblIpi(1).Caption
            LblVlMercadoria(1).Caption = CDbl(LblVlMercadoria(1).Caption) + _
                                (VFX_ITENS(XGI_INDICE, 3) * VFX_ITENS(XGI_INDICE, 4))
            LblIpi(1).Caption = CDbl(LblIpi(1).Caption) + (VFX_ITENS(XGI_INDICE, 5))
        End If
    Next
    LblValorTotal.Caption = (CDbl(LblVlMercadoria(1).Caption) + _
                             CDbl(LblFrete(1).Caption) + _
                             CDbl(LblSeguro(1).Caption) + _
                             CDbl(LblOutrasDespesas(1).Caption) + _
                             CDbl(LblIpi(1).Caption)) - _
                             CDbl(LblDescontos(1).Caption)
    LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 2)
    LblVlMercadoria(1).Caption = FunFormtCasaDesc(LblVlMercadoria(1).Caption, 2)
    LblIpi(1).Caption = FunFormtCasaDesc(LblIpi(1).Caption, 2)
End Sub
