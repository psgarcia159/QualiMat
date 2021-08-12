VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Begin VB.Form FrmMateriais 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Materiais"
   ClientHeight    =   8985
   ClientLeft      =   1890
   ClientTop       =   2370
   ClientWidth     =   9540
   Icon            =   "FrmMateriais.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8985
   ScaleWidth      =   9540
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel PanCadUnidade 
      Height          =   1455
      Left            =   2640
      TabIndex        =   34
      Top             =   2760
      Visible         =   0   'False
      Width           =   4395
      _Version        =   65536
      _ExtentX        =   7752
      _ExtentY        =   2566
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
      Begin VB.TextBox TxtValorUnidade 
         Height          =   315
         Left            =   1875
         TabIndex        =   37
         Top             =   600
         Width           =   1125
      End
      Begin VB.CommandButton CmdConfirmarUnidade 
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
         Left            =   1875
         TabIndex        =   39
         Top             =   1005
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairUnidade 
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
         Left            =   3120
         TabIndex        =   40
         Top             =   1005
         Width           =   1140
      End
      Begin VB.TextBox TxtUnidade 
         Height          =   315
         Left            =   1875
         MaxLength       =   2
         TabIndex        =   36
         Top             =   240
         Width           =   765
      End
      Begin VB.Label LblUnidadePadrao 
         BackColor       =   &H00E0E0E0&
         Caption         =   "UnPadrao"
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
         Left            =   3120
         TabIndex        =   38
         Top             =   645
         Width           =   885
      End
      Begin VB.Label LblNovaUnidade 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         Left            =   240
         TabIndex        =   51
         Top             =   652
         Width           =   1605
      End
      Begin VB.Label LblUnidade 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Sigla da Unidade:"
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
         Left            =   195
         TabIndex        =   35
         Top             =   285
         Width           =   1605
      End
   End
   Begin MSAdodcLib.Adodc DatCategorias 
      Height          =   375
      Left            =   240
      Top             =   9360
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
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   8160
      TabIndex        =   48
      Top             =   8600
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   6720
      TabIndex        =   47
      Top             =   8600
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatFabricantes 
      Height          =   375
      Left            =   2640
      Top             =   9360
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
   Begin MSAdodcLib.Adodc DatClasseABC 
      Height          =   375
      Left            =   4920
      Top             =   9360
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
      Caption         =   "DatClasse ABC"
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
   Begin TabDlg.SSTab TabMateriais 
      Height          =   8505
      Left            =   0
      TabIndex        =   0
      Top             =   15
      Width           =   9555
      _ExtentX        =   16854
      _ExtentY        =   15002
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Dados do Material"
      TabPicture(0)   =   "FrmMateriais.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FraDados"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "txtLembrete"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Unidades de Fornecimento"
      TabPicture(1)   =   "FrmMateriais.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "LblUnidadeExclusao"
      Tab(1).Control(1)=   "CmdUnidadeFornecimento"
      Tab(1).Control(2)=   "cmdExcluirUnidade"
      Tab(1).Control(3)=   "CmdUnidadeControle"
      Tab(1).Control(4)=   "CmdAlterarUnidade"
      Tab(1).Control(5)=   "CmdInserirUnidade"
      Tab(1).Control(6)=   "TDBGrid1"
      Tab(1).ControlCount=   7
      Begin VB.TextBox txtLembrete 
         Height          =   735
         Left            =   2280
         TabIndex        =   66
         Top             =   4560
         Width           =   6255
      End
      Begin Threed.SSFrame FraDados 
         Height          =   8025
         Left            =   120
         TabIndex        =   49
         Top             =   360
         Width           =   9315
         _Version        =   65536
         _ExtentX        =   16431
         _ExtentY        =   14155
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.Frame Frame1 
            Height          =   1530
            Left            =   120
            TabIndex        =   69
            Top             =   5400
            Width           =   9075
            Begin VB.Frame Frame4 
               Height          =   420
               Left            =   2040
               TabIndex        =   83
               Top             =   960
               Width           =   1700
               Begin Threed.SSOption OptServicoEspSim 
                  Height          =   255
                  Left            =   70
                  TabIndex        =   84
                  Top             =   120
                  Width           =   735
                  _Version        =   65536
                  _ExtentX        =   1296
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Sim"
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
               Begin Threed.SSOption OptServicoEspNao 
                  Height          =   255
                  Left            =   960
                  TabIndex        =   85
                  Top             =   120
                  Width           =   600
                  _Version        =   65536
                  _ExtentX        =   1058
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Não"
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
            End
            Begin VB.TextBox txtEmailAlerta 
               Enabled         =   0   'False
               Height          =   330
               Left            =   5025
               MaxLength       =   100
               TabIndex        =   82
               Top             =   1050
               Width           =   3960
            End
            Begin VB.Frame Frame3 
               Height          =   420
               Left            =   6600
               TabIndex        =   77
               Top             =   120
               Width           =   1700
               Begin Threed.SSOption OptPCSim 
                  Height          =   255
                  Left            =   70
                  TabIndex        =   78
                  Top             =   120
                  Width           =   735
                  _Version        =   65536
                  _ExtentX        =   1296
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Sim"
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
               Begin Threed.SSOption OptPCNao 
                  Height          =   255
                  Left            =   960
                  TabIndex        =   79
                  Top             =   120
                  Width           =   600
                  _Version        =   65536
                  _ExtentX        =   1058
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Não"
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
            End
            Begin VB.Frame Frame2 
               Height          =   420
               Left            =   2040
               TabIndex        =   74
               Top             =   120
               Width           =   1700
               Begin Threed.SSOption OptRLSim 
                  Height          =   255
                  Left            =   70
                  TabIndex        =   75
                  Top             =   120
                  Width           =   735
                  _Version        =   65536
                  _ExtentX        =   1296
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Sim"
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
               Begin Threed.SSOption OptRLNao 
                  Height          =   255
                  Left            =   960
                  TabIndex        =   76
                  Top             =   120
                  Width           =   600
                  _Version        =   65536
                  _ExtentX        =   1058
                  _ExtentY        =   450
                  _StockProps     =   78
                  Caption         =   "Não"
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
            End
            Begin VB.TextBox TxtValorReferencia 
               Alignment       =   1  'Right Justify
               Height          =   330
               Left            =   2040
               MaxLength       =   20
               TabIndex        =   70
               Top             =   600
               Width           =   1695
            End
            Begin VB.Label lblServicoEspecializado 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Serv. especializado?"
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
               TabIndex        =   87
               ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
               Top             =   1080
               Width           =   1785
            End
            Begin VB.Label lblEmailAlerta 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "E-mail Alerta:"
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
               Left            =   3840
               TabIndex        =   86
               ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
               Top             =   1080
               Width           =   1140
            End
            Begin VB.Label lblRequisitoLegal 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Requisito Legal:"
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
               Left            =   550
               TabIndex        =   73
               ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
               Top             =   240
               Width           =   1395
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Passível de Contrato:"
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
               Left            =   4650
               TabIndex        =   72
               ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
               Top             =   240
               Width           =   1845
            End
            Begin VB.Label lblValorReferencia 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Valor de Referência:"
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
               TabIndex        =   71
               ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
               Top             =   660
               Width           =   1755
            End
         End
         Begin VB.TextBox TxtCodOrcamento 
            Height          =   330
            Left            =   4860
            MaxLength       =   20
            TabIndex        =   68
            Top             =   7560
            Visible         =   0   'False
            Width           =   3480
         End
         Begin Threed.SSPanel PanCategoria 
            Height          =   540
            Left            =   1920
            TabIndex        =   33
            Top             =   1320
            Visible         =   0   'False
            Width           =   6615
            _Version        =   65536
            _ExtentX        =   11668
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
            BorderWidth     =   1
            BevelInner      =   1
            Begin VB.CommandButton CmdFechar 
               BackColor       =   &H00000000&
               Caption         =   "X"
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
               Left            =   6315
               TabIndex        =   64
               Top             =   60
               Width           =   240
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
               Height          =   225
               Index           =   5
               Left            =   960
               TabIndex        =   63
               Top             =   1785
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
               TabIndex        =   62
               Top             =   1785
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
               Height          =   225
               Index           =   4
               Left            =   960
               TabIndex        =   61
               Top             =   1485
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
               TabIndex        =   60
               Top             =   1485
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
               Height          =   225
               Index           =   3
               Left            =   960
               TabIndex        =   59
               Top             =   1170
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
               TabIndex        =   58
               Top             =   1170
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
               Height          =   225
               Index           =   2
               Left            =   960
               TabIndex        =   57
               Top             =   870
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
               TabIndex        =   56
               Top             =   870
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
               Height          =   225
               Index           =   1
               Left            =   960
               TabIndex        =   55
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
               TabIndex        =   54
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
               Height          =   225
               Index           =   0
               Left            =   960
               TabIndex        =   53
               Top             =   255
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
               TabIndex        =   52
               Top             =   255
               Width           =   765
            End
         End
         Begin VB.TextBox TxtLocalizacao 
            Height          =   330
            Left            =   6735
            MaxLength       =   10
            TabIndex        =   19
            Top             =   1995
            Width           =   1695
         End
         Begin VB.CheckBox ChkInventario 
            Alignment       =   1  'Right Justify
            Caption         =   "Inventário:"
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
            Left            =   5655
            TabIndex        =   26
            Top             =   2805
            Width           =   1275
         End
         Begin VB.TextBox TxtReposicao 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   2175
            TabIndex        =   25
            Top             =   2730
            Width           =   1695
         End
         Begin VB.TextBox TxtEstMaximo 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   6735
            TabIndex        =   23
            Top             =   2370
            Width           =   1695
         End
         Begin VB.TextBox TxtEstMinimo 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   2175
            TabIndex        =   21
            Top             =   2370
            Width           =   1695
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   915
            Left            =   2160
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   28
            Top             =   3105
            Width           =   6225
         End
         Begin VB.TextBox TxtPercIPI 
            Alignment       =   1  'Right Justify
            Height          =   330
            Left            =   2175
            TabIndex        =   17
            Top             =   1995
            Width           =   1095
         End
         Begin VB.TextBox TxtGenerico 
            Height          =   330
            Left            =   2175
            MaxLength       =   50
            TabIndex        =   15
            Top             =   1635
            Width           =   6255
         End
         Begin VB.TextBox TxtIdentificacao 
            Height          =   330
            Left            =   2175
            MaxLength       =   50
            TabIndex        =   13
            Top             =   1260
            Width           =   6255
         End
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmMateriais.frx":0044
            Height          =   330
            Left            =   3495
            TabIndex        =   5
            Top             =   525
            Width           =   4755
            _ExtentX        =   8387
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
            Left            =   2175
            TabIndex        =   4
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "999.99.99.99"
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimparCategoria 
            Height          =   330
            Left            =   8700
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   525
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMateriais.frx":0060
            Picture         =   "FrmMateriais.frx":04B2
         End
         Begin Threed.SSCommand cmdCategorias 
            Height          =   330
            Left            =   8280
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   525
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   582
            _StockProps     =   78
            Caption         =   "V"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
            AutoSize        =   1
            MouseIcon       =   "FrmMateriais.frx":05C4
            Picture         =   "FrmMateriais.frx":0A16
         End
         Begin VB.TextBox TxtCodigoInsumo 
            Height          =   330
            Left            =   2175
            MaxLength       =   4
            TabIndex        =   9
            Top             =   900
            Width           =   1215
         End
         Begin MSDataListLib.DataCombo cboTipoInsumo 
            Bindings        =   "FrmMateriais.frx":0A32
            Height          =   330
            Left            =   3480
            TabIndex        =   31
            ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
            Top             =   7080
            Width           =   4875
            _ExtentX        =   8599
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "tiin_tx_Descricao"
            BoundColumn     =   "tiin_id_TipoInsumo"
            Text            =   "CboTipoInsumo"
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
         Begin MSMask.MaskEdBox mskTipoInsumo 
            Height          =   330
            Left            =   2160
            TabIndex        =   30
            ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
            Top             =   7080
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   582
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimparTipoInsumo 
            Height          =   330
            Left            =   8400
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   7080
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmMateriais.frx":0A4E
            Picture         =   "FrmMateriais.frx":0EA0
         End
         Begin MSDataListLib.DataCombo CboRamoAtv 
            Bindings        =   "FrmMateriais.frx":0FB2
            Height          =   330
            Left            =   2160
            TabIndex        =   80
            Top             =   5040
            Width           =   6270
            _ExtentX        =   11060
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "raat_tx_descricao"
            BoundColumn     =   "raat_cd_RamoAtividade"
            Text            =   ""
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
         Begin MSAdodcLib.Adodc DatRamoAtv 
            Height          =   375
            Left            =   7440
            Top             =   5040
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
            Caption         =   "AdodcRamoAtv"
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
         Begin VB.Label LblNomeFantasia 
            Caption         =   "Ramos de Atividades:"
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
            Left            =   120
            TabIndex        =   81
            Top             =   5040
            Width           =   1935
         End
         Begin VB.Label lblLembrete 
            AutoSize        =   -1  'True
            Caption         =   "Lembrete:"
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
            Height          =   195
            Left            =   1200
            TabIndex        =   67
            Top             =   4320
            Width           =   855
         End
         Begin VB.Label lblTipoInsumo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tipo Insumo:"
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
            Left            =   960
            TabIndex        =   65
            ToolTipText     =   "Tipo do insumo para controle no módulo de Orçamento Obra"
            Top             =   7200
            Width           =   1110
         End
         Begin VB.Label LblCodigoEstoque 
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
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   5355
            TabIndex        =   11
            Top             =   900
            Width           =   2295
         End
         Begin VB.Label Label1 
            Caption         =   "Código de Estoque:"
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
            Left            =   3495
            TabIndex        =   10
            Top             =   960
            Width           =   1815
         End
         Begin VB.Label LlbCodOrcamento 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Código de relacionamento com sistema de Orçamento:"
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
            Left            =   90
            TabIndex        =   29
            Top             =   7635
            Visible         =   0   'False
            Width           =   4635
         End
         Begin VB.Label LblLocalizacao 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Localização:"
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
            Left            =   5520
            TabIndex        =   18
            Top             =   2160
            Width           =   1095
         End
         Begin VB.Label LblEstMinimo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Estoque Minimo:"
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
            TabIndex        =   20
            Top             =   2430
            Width           =   1410
         End
         Begin VB.Label LblReposicao 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Ponto de Reposição:"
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
            Left            =   270
            TabIndex        =   24
            Top             =   2805
            Width           =   1800
         End
         Begin VB.Label LblEstMaximo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Estoque Maximo:"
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
            Left            =   5160
            TabIndex        =   22
            Top             =   2505
            Width           =   1455
         End
         Begin VB.Label LblCodReduzido 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   330
            Left            =   2175
            TabIndex        =   2
            Top             =   165
            Width           =   1215
         End
         Begin VB.Label LblCodigoReduzido 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Código Reduzido:"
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
            Left            =   555
            TabIndex        =   1
            Top             =   240
            Width           =   1515
         End
         Begin VB.Label lblCategorias 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Left            =   1185
            TabIndex        =   3
            Top             =   600
            Width           =   885
         End
         Begin VB.Label LblCodigoInsumo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Código do Insumo:"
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
            TabIndex        =   8
            Top             =   975
            Width           =   1590
         End
         Begin VB.Label lblIdentificacao 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Identificação:"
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
            Left            =   885
            TabIndex        =   12
            Top             =   1335
            Width           =   1185
         End
         Begin VB.Label lblNomeGenerico 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nome Generico:"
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
            TabIndex        =   14
            Top             =   1695
            Width           =   1380
         End
         Begin VB.Label LblDescricaoSucinta 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Descrição Completa:"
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
            TabIndex        =   27
            Top             =   3480
            Width           =   1770
         End
         Begin VB.Label lblPercIPI 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Percentual de IPI:"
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
            Left            =   510
            TabIndex        =   16
            Top             =   2070
            Width           =   1560
         End
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   3765
         Left            =   -74880
         TabIndex        =   41
         Top             =   480
         Width           =   7530
         _ExtentX        =   13282
         _ExtentY        =   6641
         _LayoutType     =   4
         _RowHeight      =   20
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Unidade"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Fator de Conversão de Controle"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "General Number"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   80
         Columns(2)._MaxComboItems=   5
         Columns(2).ValueItems(0)._DefaultItem=   0
         Columns(2).ValueItems(0).Value=   "S"
         Columns(2).ValueItems(0).Value.vt=   8
         Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
         Columns(2).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
         Columns(2).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
         Columns(2).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////hIaEhIaE"
         Columns(2).ValueItems(0).DisplayValue(5)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////AP///////////4SGhP//////////"
         Columns(2).ValueItems(0).DisplayValue(6)=   "/////////////////////////4SGhP///////////wD///////////+EhoT///////////8AAAD/"
         Columns(2).ValueItems(0).DisplayValue(7)=   "//////////////////+EhoT///////////8A////////////hIaE////////AAAAAAAAAAAA////"
         Columns(2).ValueItems(0).DisplayValue(8)=   "////////////hIaE////////////AP///////////4SGhP///wAAAAAAAAAAAAAAAAAAAP//////"
         Columns(2).ValueItems(0).DisplayValue(9)=   "/////4SGhP///////////wD///////////+EhoT///8AAAAAAAD///8AAAAAAAAAAAD///////+E"
         Columns(2).ValueItems(0).DisplayValue(10)=   "hoT///////////8A////////////hIaE////AAAA////////////AAAAAAAAAAAA////hIaE////"
         Columns(2).ValueItems(0).DisplayValue(11)=   "////////AP///////////4SGhP///////////////////////wAAAAAAAP///4SGhP//////////"
         Columns(2).ValueItems(0).DisplayValue(12)=   "/wD///////////+EhoT///////////////////////////8AAAD///+EhoT///////////8A////"
         Columns(2).ValueItems(0).DisplayValue(13)=   "////////hIaE////////////////////////////////////hIaE////////////AP//////////"
         Columns(2).ValueItems(0).DisplayValue(14)=   "/4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////wD/////////////////"
         Columns(2).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
         Columns(2).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
         Columns(2).ValueItems(0).DisplayValue.vt=   9
         Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems(1)._DefaultItem=   0
         Columns(2).ValueItems(1).Value=   "N"
         Columns(2).ValueItems(1).Value.vt=   8
         Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(2).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(2).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(2).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(2).ValueItems(1).DisplayValue(5)=   "AP///////////4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////////wAA"
         Columns(2).ValueItems(1).DisplayValue(6)=   "////////////hIaE////////////////////////////////////hIaE////////////////AAD/"
         Columns(2).ValueItems(1).DisplayValue(7)=   "//////////+EhoT///////////////////////////////////+EhoT///////////////8AAP//"
         Columns(2).ValueItems(1).DisplayValue(8)=   "/////////4SGhP///////////////////////////////////4SGhP///////////////wAA////"
         Columns(2).ValueItems(1).DisplayValue(9)=   "////////hIaE////////////////////////////////////hIaE////////////////AAD/////"
         Columns(2).ValueItems(1).DisplayValue(10)=   "//////+EhoT///////////////////////////////////+EhoT///////////////8AAP//////"
         Columns(2).ValueItems(1).DisplayValue(11)=   "/////4SGhP///////////////////////////////////4SGhP///////////////wAA////////"
         Columns(2).ValueItems(1).DisplayValue(12)=   "////hIaE////////////////////////////////////hIaE////////////////AAD/////////"
         Columns(2).ValueItems(1).DisplayValue(13)=   "//+EhoT///////////////////////////////////+EhoT///////////////8AAP//////////"
         Columns(2).ValueItems(1).DisplayValue(14)=   "/4SGhP///////////////////////////////////4SGhP///////////////wAA////////////"
         Columns(2).ValueItems(1).DisplayValue(15)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////////AAD/////////////"
         Columns(2).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(2).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(2).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(2).ValueItems(1).DisplayValue.vt=   9
         Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(2).ValueItems.Count=   2
         Columns(2).Caption=   "Padrão Controle"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Fator de Conversão Fornecimento"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "General Number"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   80
         Columns(4)._MaxComboItems=   5
         Columns(4).ValueItems(0)._DefaultItem=   0
         Columns(4).ValueItems(0).Value=   "S"
         Columns(4).ValueItems(0).Value.vt=   8
         Columns(4).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(4).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
         Columns(4).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
         Columns(4).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
         Columns(4).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
         Columns(4).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////hIaEhIaE"
         Columns(4).ValueItems(0).DisplayValue(5)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////AP///////////4SGhP//////////"
         Columns(4).ValueItems(0).DisplayValue(6)=   "/////////////////////////4SGhP///////////wD///////////+EhoT///////////8AAAD/"
         Columns(4).ValueItems(0).DisplayValue(7)=   "//////////////////+EhoT///////////8A////////////hIaE////////AAAAAAAAAAAA////"
         Columns(4).ValueItems(0).DisplayValue(8)=   "////////////hIaE////////////AP///////////4SGhP///wAAAAAAAAAAAAAAAAAAAP//////"
         Columns(4).ValueItems(0).DisplayValue(9)=   "/////4SGhP///////////wD///////////+EhoT///8AAAAAAAD///8AAAAAAAAAAAD///////+E"
         Columns(4).ValueItems(0).DisplayValue(10)=   "hoT///////////8A////////////hIaE////AAAA////////////AAAAAAAAAAAA////hIaE////"
         Columns(4).ValueItems(0).DisplayValue(11)=   "////////AP///////////4SGhP///////////////////////wAAAAAAAP///4SGhP//////////"
         Columns(4).ValueItems(0).DisplayValue(12)=   "/wD///////////+EhoT///////////////////////////8AAAD///+EhoT///////////8A////"
         Columns(4).ValueItems(0).DisplayValue(13)=   "////////hIaE////////////////////////////////////hIaE////////////AP//////////"
         Columns(4).ValueItems(0).DisplayValue(14)=   "/4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////wD/////////////////"
         Columns(4).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
         Columns(4).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
         Columns(4).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
         Columns(4).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
         Columns(4).ValueItems(0).DisplayValue.vt=   9
         Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems(1)._DefaultItem=   0
         Columns(4).ValueItems(1).Value=   "N"
         Columns(4).ValueItems(1).Value.vt=   8
         Columns(4).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(4).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(4).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(4).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(4).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(4).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(4).ValueItems(1).DisplayValue(5)=   "AP///////////4SGhISGhISGhISGhISGhISGhISGhISGhISGhISGhISGhP///////////////wAA"
         Columns(4).ValueItems(1).DisplayValue(6)=   "////////////hIaE////////////////////////////////////hIaE////////////////AAD/"
         Columns(4).ValueItems(1).DisplayValue(7)=   "//////////+EhoT///////////////////////////////////+EhoT///////////////8AAP//"
         Columns(4).ValueItems(1).DisplayValue(8)=   "/////////4SGhP///////////////////////////////////4SGhP///////////////wAA////"
         Columns(4).ValueItems(1).DisplayValue(9)=   "////////hIaE////////////////////////////////////hIaE////////////////AAD/////"
         Columns(4).ValueItems(1).DisplayValue(10)=   "//////+EhoT///////////////////////////////////+EhoT///////////////8AAP//////"
         Columns(4).ValueItems(1).DisplayValue(11)=   "/////4SGhP///////////////////////////////////4SGhP///////////////wAA////////"
         Columns(4).ValueItems(1).DisplayValue(12)=   "////hIaE////////////////////////////////////hIaE////////////////AAD/////////"
         Columns(4).ValueItems(1).DisplayValue(13)=   "//+EhoT///////////////////////////////////+EhoT///////////////8AAP//////////"
         Columns(4).ValueItems(1).DisplayValue(14)=   "/4SGhP///////////////////////////////////4SGhP///////////////wAA////////////"
         Columns(4).ValueItems(1).DisplayValue(15)=   "hIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaEhIaE////////////////AAD/////////////"
         Columns(4).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(4).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(4).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(4).ValueItems(1).DisplayValue.vt=   9
         Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(4).ValueItems.Count=   2
         Columns(4).Caption=   "Padrão Fornecimento"
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Situacao"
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
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2090"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2011"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74257"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=3096"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=3016"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66066"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(2).Width=1429"
         Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1349"
         Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(22)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=74257"
         Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
         Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(28)=   "Column(3).Width=3519"
         Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=3440"
         Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=66066"
         Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(34)=   "Column(3).FetchStyle=1"
         Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(36)=   "Column(4).Width=2275"
         Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2196"
         Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66065"
         Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(42)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(44)=   "Column(5).Width=265"
         Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=185"
         Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66064"
         Splits(0)._ColumnProps(49)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(51)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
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
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=0,.fontsize=825"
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
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=66,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(37)  =   ":id=66,.wraptext=-1,.locked=-1"
         _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=63,.parent=44,.alignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=64,.parent=45"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=65,.parent=47"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=1"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=70,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(46)  =   ":id=70,.wraptext=-1,.locked=-1"
         _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=45"
         _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=47"
         _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=28,.parent=43,.alignment=1"
         _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=44"
         _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=45"
         _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=47"
         _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=20,.parent=43,.alignment=2"
         _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=44"
         _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=45"
         _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=47"
         _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=24,.parent=43"
         _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=21,.parent=44"
         _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=22,.parent=45"
         _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=23,.parent=47"
         _StyleDefs(62)  =   "Named:id=33:Normal"
         _StyleDefs(63)  =   ":id=33,.parent=0"
         _StyleDefs(64)  =   "Named:id=34:Heading"
         _StyleDefs(65)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(66)  =   ":id=34,.wraptext=-1"
         _StyleDefs(67)  =   "Named:id=35:Footing"
         _StyleDefs(68)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(69)  =   "Named:id=36:Selected"
         _StyleDefs(70)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(71)  =   "Named:id=37:Caption"
         _StyleDefs(72)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(73)  =   "Named:id=38:HighlightRow"
         _StyleDefs(74)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(75)  =   "Named:id=39:EvenRow"
         _StyleDefs(76)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(77)  =   "Named:id=40:OddRow"
         _StyleDefs(78)  =   ":id=40,.parent=33"
         _StyleDefs(79)  =   "Named:id=41:RecordSelector"
         _StyleDefs(80)  =   ":id=41,.parent=34"
         _StyleDefs(81)  =   "Named:id=42:FilterBar"
         _StyleDefs(82)  =   ":id=42,.parent=33"
      End
      Begin Threed.SSCommand CmdInserirUnidade 
         Height          =   375
         Left            =   -67320
         TabIndex        =   42
         Top             =   480
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "&Inserir"
      End
      Begin Threed.SSCommand CmdAlterarUnidade 
         Height          =   375
         Left            =   -67320
         TabIndex        =   43
         Top             =   948
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "&Alterar"
      End
      Begin Threed.SSCommand CmdUnidadeControle 
         Height          =   375
         Left            =   -67320
         TabIndex        =   45
         Top             =   1884
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "Unid. Controle"
      End
      Begin Threed.SSCommand cmdExcluirUnidade 
         Height          =   375
         Left            =   -67320
         TabIndex        =   44
         Top             =   1416
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "&Excluir"
      End
      Begin Threed.SSCommand CmdUnidadeFornecimento 
         Height          =   375
         Left            =   -67320
         TabIndex        =   46
         Top             =   2355
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "Unid. Fornec."
      End
      Begin VB.Label LblUnidadeExclusao 
         Caption         =   "Unidade Excluido"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   -74880
         TabIndex        =   50
         Top             =   4680
         Width           =   3135
      End
   End
   Begin MSAdodcLib.Adodc DatTipoInsumo 
      Height          =   375
      Left            =   7200
      Top             =   9360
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
      Caption         =   "DatTipoInsumo"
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
Attribute VB_Name = "FrmMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFL_CODIGOMATERIAL      As Long   'Armazena a chave
Dim XFO_MATERIAIS           As ADODB.Recordset

'Variáveis para viabilizar utilização dos grids unbound
Dim VFX_UNIDADE             As New XArray
Dim XFT_UNIDADE             As String   'I-Inserir, A-Alterar, E-Excluir
Dim XFT_UNIDADECONTROLE     As String
Dim XFT_UNIDADEFORNECIMENTO As String
Public XFL_ALMOXARIFADO     As String   'ARMAZENA CODIGO DO ALMOXARIFADO

'Alimenta o grid de unidades
Sub subAlimentaGrid(XLV_CodMaterial As Variant)
    Dim XLT_UNCONTROLE As String
    Dim XLT_UNFORNECEM As String

    XGT_SQL = "SELECT unfo_cd_UnidadeFornecimento, unfo_vl_UnidadePadrao, " & _
              "unfo_bl_UnidadePadrao, unfo_vl_UnidadeFornecimento, " & _
              "unfo_bl_UnidadeFornecimento, '' as Situacao " & _
              "FROM ConsEstUnidadeMateriais WHERE mate_cd_reduzido = " & _
              XLV_CodMaterial
    subCarregaVetor XGT_SQL, Array("unfo_cd_UnidadeFornecimento", "unfo_vl_UnidadePadrao", _
                                   "unfo_bl_UnidadePadrao", "unfo_vl_UnidadeFornecimento", _
                                   "unfo_bl_UnidadeFornecimento", "Situacao"), _
        VFX_UNIDADE, FrmMateriais.TDBGrid1
        
    For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
        If VFX_UNIDADE(XGI_INDICE, 2) = "S" Then
            XLT_UNCONTROLE = VFX_UNIDADE(XGI_INDICE, 0)
        End If
        If VFX_UNIDADE(XGI_INDICE, 4) = "S" Then
            XLT_UNFORNECEM = VFX_UNIDADE(XGI_INDICE, 0)
        End If
    Next
    
    Call subUnITemMovimento
End Sub

'Quando altera a categoria
Private Sub CboCategoria_Change()
  Dim XLT_GRUPOCAT    As String
  Dim XLI_POSICCAT    As Integer
  Dim XLO_CATEGORIA   As Object
  
  If CboCategoria.Text <> "" Then
    DatCategorias.Recordset.Bookmark = CboCategoria.SelectedItem
    MskCategoria.PromptInclude = False
    MskCategoria.Text = DatCategorias.Recordset.Fields("cate_cd_Estruturado").Value
    MskCategoria.PromptInclude = True
    
    If PCliente <> "APAE" Then '09/12/09
        If Not funChecaCategoria(DatCategorias.Recordset.Fields("cate_cd_Estruturado").Value, "", "", "E") Then
            subDesabHabCampos False
        Else
            subDesabHabCampos True
        End If
    Else
        subDesabHabCampos True
    End If
    cmdCategorias.Enabled = True
  Else
    'cmdCategorias.Enabled = False
  End If
End Sub

'Altera unidade
Private Sub CmdAlterarUnidade_Click()
    If Len(Trim(TDBGrid1.Columns("Unidade").Text)) <> 0 Then
        'verifica se unidade possui movimento
        If Not funChecaUnidade(XFL_CODIGOMATERIAL, TDBGrid1.Columns("Unidade").Text, "Alterar.") Then
            Exit Sub
        End If
        
        If TDBGrid1.Columns("Padrão Controle").Value = "S" Then
            MsgBox "O valor da Unidade de Controle não pode ser Alterado", vbCritical, "ATENÇÃO"
            Exit Sub
        ElseIf TDBGrid1.Columns("Padrão Fornecimento").Value = "S" Then
            MsgBox "Unidade Padrão de Fornecimento não pode ser Alterado", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        XFT_UNIDADE = "A"
        subDesabilitaBotoes
        TabMateriais.Enabled = False
        CmdGravar.Enabled = False
        CmdDesistir.Enabled = False
        TDBGrid1.Enabled = False
        PanCadUnidade.Visible = True
        PanCadUnidade.Enabled = True
        TxtUnidade.Text = TDBGrid1.Columns("Unidade").Text
        TxtUnidade.Enabled = False
        LblNovaUnidade.Caption = TDBGrid1.Columns("Unidade").Text & " ="
        
        For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
            If VFX_UNIDADE(XGI_INDICE, 2) = "S" Then
                LblUnidadePadrao.Caption = VFX_UNIDADE(XGI_INDICE, 0)
                Exit For
            End If
        Next
        
        TxtValorUnidade.Text = TDBGrid1.Columns(1).Text
        TxtValorUnidade.SetFocus
    End If
End Sub

'Desabilita botoes de unidades
Sub subDesabilitaBotoes()
    CmdInserirUnidade.Enabled = False
    CmdAlterarUnidade.Enabled = False
    cmdExcluirUnidade.Enabled = False
    CmdUnidadeControle.Enabled = False
    CmdUnidadeFornecimento.Enabled = False
End Sub

Private Sub cmdCategorias_Click()
  PanCategoria.Visible = True
  PanCategoria.Height = 540
  PanCategoria.Height = PanCategoria.Height + ((DatCategorias.Recordset!cate_cd_UltNivel - 1) * 300)
  PanCategoria.Left = (FrmMateriais.Width - PanCategoria.Width) / 2
  PanCategoria.Top = CboCategoria.Top + 400
  
  For XGI_INDICE = 0 To pCategoriaNivel
      LblNivel(XGI_INDICE).Enabled = True
      LblCategoria(XGI_INDICE).Caption = ""
  Next
  
  Call SubAjustaPainelCategoria(DatCategorias.Recordset!cate_cd_estruturado, DatCategorias.Recordset!cate_cd_UltNivel)

End Sub

'Grava unidade
Private Sub CmdConfirmarUnidade_Click()
    Dim XLT_UNCONTROLE      As String
    Dim XLF_UNCONTROLE      As Double
    Dim XLT_UNFORNECIMENTO  As String
    Dim XLF_UNFORNECIMENTO  As Double
    Dim XLF_FATUNIDFORN     As Double
    
    'verifica informações
    If Len(Trim((TxtUnidade.Text))) = 0 Then
        MsgBox "Nome da Unidade É Obrigatório", vbCritical, "ATENÇÃO"
        TxtUnidade.SetFocus
        Exit Sub
    End If
    
    If Len(Trim(TxtValorUnidade.Text)) = 0 Then
        MsgBox "Valor da Unidade é Obrigatório", vbCritical, "ATENÇÃO"
        TxtValorUnidade.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(TxtValorUnidade.Text) Then
        MsgBox "Valor da Unidade deve ser um Valor Númerico", vbCritical, "ATENÇÃO"
        TxtValorUnidade.SetFocus
        Exit Sub
    End If
    
    If CDbl(TxtValorUnidade.Text) <= 0 Then
        MsgBox "O Valor da Unidade deve ser maior ou igual a zero", vbCritical, "ATENÇÃO"
        TxtValorUnidade.SetFocus
        Exit Sub
    End If
    
    If XFT_UNIDADE = "I" Then
        If VFX_UNIDADE(0, 0) = Empty Then
            XLT_UNCONTROLE = "S"
            XLT_UNFORNECIMENTO = "S"
            XLF_UNCONTROLE = TxtValorUnidade.Text
            XLF_UNFORNECIMENTO = TxtValorUnidade.Text
        Else
            XLT_UNCONTROLE = "N"
            XLT_UNFORNECIMENTO = "N"
            XLF_UNCONTROLE = TxtValorUnidade.Text
            For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
                If VFX_UNIDADE(XGI_INDICE, 4) = "S" Then
                    XLF_FATUNIDFORN = VFX_UNIDADE(XGI_INDICE, 1)
                    Exit For
                End If
            Next
            XLF_UNFORNECIMENTO = XLF_UNCONTROLE / XLF_FATUNIDFORN
        End If
        
        subInsereRegistroVetor Array(TxtUnidade.Text, XLF_UNCONTROLE, _
        XLT_UNCONTROLE, XLF_UNFORNECIMENTO, XLT_UNFORNECIMENTO, XFT_UNIDADE), _
        VFX_UNIDADE, TDBGrid1
    
    ElseIf XFT_UNIDADE = "A" Then
        XLF_UNCONTROLE = TxtValorUnidade.Text
        TDBGrid1.Columns(1).Text = XLF_UNCONTROLE
        TDBGrid1.Update
        
        If TDBGrid1.Columns("Padrão Fornecimento").Value = "S" Then
            For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
                If VFX_UNIDADE(XGI_INDICE, 4) <> "S" Then
                    VFX_UNIDADE(XGI_INDICE, 3) = VFX_UNIDADE(XGI_INDICE, 1) / XLF_UNCONTROLE
                End If
            Next
            TDBGrid1.ReBind
            TDBGrid1.Refresh
        Else
            For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
                If VFX_UNIDADE(XGI_INDICE, 4) = "S" Then
                    XLF_FATUNIDFORN = VFX_UNIDADE(XGI_INDICE, 1)
                    Exit For
                End If
            Next
            XLF_UNFORNECIMENTO = XLF_UNCONTROLE / XLF_FATUNIDFORN
            TDBGrid1.Columns(3).Text = XLF_UNFORNECIMENTO
            TDBGrid1.Columns("Situacao").Text = "A"
            TDBGrid1.Update
        End If
    End If
    
    PanCadUnidade.Enabled = False
    PanCadUnidade.Visible = False
    
    If VFX_UNIDADE(0, 0) <> Empty Then
        subHabilitaBotoes
    Else
        CmdInserirUnidade.Enabled = True
    End If
    
    TabMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub

' Cancela operacao
Private Sub CmdDesistir_Click()
    Unload Me
End Sub

'Exclui unidade
Private Sub CmdExcluirUnidade_Click()
    If Len(Trim(TDBGrid1.Columns("Unidade").Text)) <> 0 Then
        'verifica se unidade possui movimento
        If Not funChecaUnidade(XFL_CODIGOMATERIAL, TDBGrid1.Columns("Unidade").Text, "Excluir.") Then
            Exit Sub
        End If
        
        'verifica se é unidade de controle ou fornecimento
        If TDBGrid1.Columns("Padrão Controle").Value = "S" Then
            MsgBox "Unidade Padrão de Controle não pode ser excluida", vbCritical, "ATENÇÃO"
            Exit Sub
        ElseIf TDBGrid1.Columns("Padrão Fornecimento").Value = "S" Then
            MsgBox "Unidade Padrão de Fornecimento não pode ser excluida", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                TDBGrid1.Columns("Padrão Controle").Text = "N"
                TDBGrid1.Columns("Padrão Fornecimento").Text = "N"
                TDBGrid1.Columns("Situacao").Text = "E"
            End If
        Else
            If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                TDBGrid1.Columns("Situacao").Text = ""
            End If
        End If
        
        TDBGrid1.Enabled = True
        TDBGrid1.Update
        subHabilitaBotoes
    End If
    Exit Sub
    
ErroExcluir:
    funTrataErros (ComMensagem)
    Resume Next
End Sub
Function funChecaUnidade(XLL_CODIGOMATERIAL As Long, _
                         XLT_UNIDADE As String, _
                         XLT_MENSAGEM As String) As Boolean
            
    funChecaUnidade = True
    SubQOpenRecordset XFO_MATERIAIS, "SELECT * FROM ItensSaida WHERE mate_cd_reduzido = " & _
    XLL_CODIGOMATERIAL & " AND unfo_cd_UnidadeFornecimento = '" & XLT_UNIDADE & "'", Estatico
    If Not XFO_MATERIAIS.EOF Then
        MsgBox "Existe Saída de Material com esta Unidade de Medida, Não é Permitido " & XLT_MENSAGEM, vbCritical, "ATENÇÃO"
        funChecaUnidade = False
        Exit Function
    End If
    XFO_MATERIAIS.Close
    
    SubQOpenRecordset XFO_MATERIAIS, "SELECT * FROM itensSolicitacoes WHERE mate_cd_reduzido = " & _
    XFL_CODIGOMATERIAL & " AND unfo_cd_UnidadeFornecimento = '" & XLT_UNIDADE & "'", Estatico
    If Not XFO_MATERIAIS.EOF Then
        MsgBox "Existem Solicitações (Compras) com esta Unidade de Medida, Não é Permitido " & XLT_MENSAGEM, vbCritical, "ATENÇÃO"
        funChecaUnidade = False
        Exit Function
    End If
    XFO_MATERIAIS.Close
    
    SubQOpenRecordset XFO_MATERIAIS, "SELECT * FROM ItensEntrada WHERE mate_cd_reduzido = " & _
    XFL_CODIGOMATERIAL & " AND unfo_cd_UnidadeFornecimento = '" & XLT_UNIDADE & "'", Estatico
    If Not XFO_MATERIAIS.EOF Then
        MsgBox "Existe Entrada de Material com esta Unidade de Medida, Não é Permitido " & XLT_MENSAGEM, vbCritical, "ATENÇÃO"
        funChecaUnidade = False
        Exit Function
    End If
    XFO_MATERIAIS.Close
    
    SubQOpenRecordset XFO_MATERIAIS, "SELECT * FROM ItensRM WHERE mate_cd_reduzido = " & _
    XFL_CODIGOMATERIAL & " AND unfo_cd_UnidadeFornecimento = '" & XLT_UNIDADE & "'", Estatico
    If Not XFO_MATERIAIS.EOF Then
        MsgBox "Existe RM com esta Unidade de Medida, Não é Permitido " & XLT_MENSAGEM, vbCritical, "ATENÇÃO"
        funChecaUnidade = False
        Exit Function
    End If
    XFO_MATERIAIS.Close
    
End Function

'habilita botoes de uinidade
Sub subHabilitaBotoes()
    CmdInserirUnidade.Enabled = True
    CmdAlterarUnidade.Enabled = True
    CmdUnidadeControle.Enabled = True
    CmdUnidadeFornecimento.Enabled = True
    Call subUnITemMovimento
    cmdExcluirUnidade.Enabled = True
    Exit Sub
ErroHabilitaBotoes:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdFechar_Click()
  PanCategoria.Visible = False
End Sub

'Preparar Insercao da unidade padrão
Private Sub CmdInserirUnidade_Click()
    XFT_UNIDADE = "I"
    subDesabilitaBotoes
    PanCadUnidade.Visible = True
    PanCadUnidade.Enabled = True
    TxtUnidade.Enabled = True
    TxtUnidade.Text = ""
    
    If VFX_UNIDADE(0, 0) = Empty Then
        LblNovaUnidade.Caption = " Unidade ="
        TxtValorUnidade.Text = 1
        TxtValorUnidade.Enabled = False
        LblUnidadePadrao.Caption = ""
    Else
        For XGI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
            LblNovaUnidade.Caption = "="
            TxtValorUnidade.Text = 0
            TxtValorUnidade.Enabled = True
            If VFX_UNIDADE(XGI_INDICE, 2) = "S" Then
                LblUnidadePadrao.Caption = VFX_UNIDADE(XGI_INDICE, 0)
                Exit For
            End If
            
        Next
    End If
    
    TxtUnidade.TabIndex = 1
    TxtValorUnidade.TabIndex = 2
    CmdConfirmarUnidade.TabIndex = 3
    CmdSairUnidade.TabIndex = 4
    TabMateriais.Tab = 1
    TabMateriais.Enabled = False
    CmdGravar.Enabled = False
    CmdDesistir.Enabled = False
    TxtUnidade.SetFocus
End Sub

Private Sub CmdLimparCategoria_Click()
    CboCategoria.BoundText = 0
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
End Sub

Private Sub CmdLimparTipoInsumo_Click()
    cboTipoInsumo.BoundText = 0
    mskTipoInsumo.Mask = ""
    mskTipoInsumo.Text = ""
End Sub

'Unidade de controle padrão
Private Sub CmdUnidadeControle_Click()
    Dim XLI_POSICAO As Integer
    Dim XLI_POSPADRAO As Integer
    
    If VFX_UNIDADE(0, 0) <> Empty Then
        XLI_POSICAO = TDBGrid1.Bookmark
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Padrão Controle").Value = "S" Then
                XLI_POSPADRAO = TDBGrid1.Bookmark
                If XLI_POSPADRAO = XLI_POSICAO Then
                    MsgBox "Esta já é a Unidade de Controle Padrão!", vbCritical, "ATENÇÃO"
                    Exit Sub
                Else
                    If MsgBox("Já existe uma Unidade de Controle Padrão. Deseja alterar?", _
                    vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma alteração
                        TDBGrid1.Columns("Padrão Controle").Text = "N"
                        TDBGrid1.Update
                        TDBGrid1.Bookmark = XLI_POSICAO
                        TDBGrid1.Columns("Padrão Controle").Text = "S"
                        If TDBGrid1.Columns("Situacao").Text = "E" Then
                            TDBGrid1.Columns("Situacao").Text = ""
                        End If
                        subAtualizaFator TDBGrid1.Columns("Fator de Conversão de Controle"), XLI_POSICAO, 1
                        TDBGrid1.Bookmark = XLI_POSICAO
                        TDBGrid1.Update
                        XFT_UNIDADECONTROLE = "S"
                        Exit Sub
                    Else
                        Exit Sub
                    End If
                End If
            End If
            TDBGrid1.MoveNext
        Loop
        TDBGrid1.Bookmark = XLI_POSICAO
        TDBGrid1.Columns("Padrão Controle").Text = "S"
        TDBGrid1.Update
        XFT_UNIDADECONTROLE = "S"
    End If
End Sub

'Sair da inclusão de unidades
Private Sub CmdSairUnidade_Click()
    PanCadUnidade.Visible = False
    PanCadUnidade.Enabled = False
    TabMateriais.Enabled = True
    CmdGravar.Enabled = True
    CmdDesistir.Enabled = True
    TDBGrid1.Enabled = True
    subHabilitaBotoes
    TDBGrid1.SetFocus
    Exit Sub
End Sub

Private Sub CmdUnidadeFornecimento_Click()
    Dim XLI_POSICAO As Integer
    Dim XLI_POSPADRAO As Integer
    If VFX_UNIDADE(0, 0) <> Empty Then
        XLI_POSICAO = TDBGrid1.Bookmark
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Padrão Fornecimento").Value = "S" Then
                XLI_POSPADRAO = TDBGrid1.Bookmark
                If XLI_POSPADRAO = XLI_POSICAO Then
                    MsgBox "Esta já é a Unidade de Fornecimento Padrão!", vbCritical, "ATENÇÃO"
                    Exit Sub
                Else
                    If MsgBox("Já existe uma Unidade de Fornecimento Padrão. Deseja alterar?", _
                    vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma alteração
                        TDBGrid1.Columns("Padrão Fornecimento").Text = "N"
                        TDBGrid1.Update
                        TDBGrid1.Bookmark = XLI_POSICAO
                        TDBGrid1.Columns("Padrão Fornecimento").Text = "S"
                        If TDBGrid1.Columns("Situacao").Text = "E" Then
                            TDBGrid1.Columns("Situacao").Text = ""
                        End If
                        subAtualizaFator TDBGrid1.Columns("Fator de Conversão Fornecimento"), XLI_POSICAO, 2
                        TDBGrid1.Bookmark = XLI_POSICAO
                        TDBGrid1.Update
                        XFT_UNIDADEFORNECIMENTO = "S"
                        Exit Sub
                    Else
                        Exit Sub
                    End If
                End If
            End If
            TDBGrid1.MoveNext
        Loop
        TDBGrid1.Bookmark = XLI_POSICAO
        TDBGrid1.Columns("Padrão Fornecimento").Text = "S"
        TDBGrid1.Update
        XFT_UNIDADEFORNECIMENTO = "S"
    End If
End Sub

'Carregando Formulario
Private Sub Form_Load()
    Set Formulario = FrmMateriais
    'carrega as categorias
    subConectarControleDadosNV DatCategorias, "SELECT * FROM ConsGENCatCombo order by cate_cd_Estruturado", Estatico
    'carrega os fabricantes
    subConectarControleDadosNV DatFabricantes, "SELECT * FROM Fabricantes", Estatico
    'carrega as classe
    subConectarControleDadosNV DatClasseABC, "SELECT * FROM ClasseABC", Estatico
    'carrega os tipos insumos
    subConectarControleDadosNV DatTipoInsumo, "SELECT * FROM TiposInsumos", Estatico
    'carrega os ramos de atividades
    subConectarControleDadosNV DatRamoAtv, "SELECT * FROM RamosAtividades ORDER BY raat_tx_descricao", Estatico
    
    MskCategoria.Mask = pCategoriaMascara
    
    If XInserir = "I" Then
        Me.Caption = Me.Caption & " - Inclusão"
        XFL_CODIGOMATERIAL = Chave
        subPrepararInsercao
        subDesabHabCampos False
        subHabilitaBotoes
    ElseIf XInserir = "A" Then
        Me.Caption = Me.Caption & " - Alteração"
        XFL_CODIGOMATERIAL = Chave
        subPreencheCampos
        subHabilitaBotoes
    End If
    
    If (PControleOrcamentoObra) Then
        FraDados.Height = 8025
        TabMateriais.Height = 8505
        CmdGravar.Top = 8600
        CmdDesistir.Top = 8600
        FrmMateriais.Height = 9405
    Else
        FraDados.Height = 7065
        TabMateriais.Height = 7545
        FrmMateriais.Height = 8520
        CmdGravar.Top = 7680
        CmdDesistir.Top = 7680
        mskTipoInsumo.Top = 7080
        cboTipoInsumo.Top = 7080
        CmdLimparTipoInsumo.Top = 7080
    End If
    
End Sub

' Prepara para inclusão
Sub subPrepararInsercao()
    LblCodReduzido.Caption = ""
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
    CboCategoria.Text = ""
    LblCodigoReduzido(0).Visible = False
    LblCodReduzido.Visible = False
    TxtIdentificacao.Text = ""
    TxtGenerico.Text = ""
    TxtLocalizacao.Text = ""
    TxtPercIPI.Text = FormatNumber(0, 2)
    TxtEstMinimo.Text = FormatNumber(0, 2)
    TxtEstMaximo.Text = FormatNumber(0, 2)
    TxtReposicao.Text = FormatNumber(0, 2)
    ChkInventario.Value = False
    TxtDescricao.Text = ""
    TxtCodOrcamento.Text = ""
    subAlimentaGrid 0
    MskCategoria.Enabled = True
    CboCategoria.Enabled = True
    CmdLimparCategoria.Enabled = True
    CmdUnidadeControle.Enabled = False
    CmdUnidadeFornecimento.Enabled = False
    'Inclusão dos campos por Filipe Roger 29/10/2015
    TxtValorReferencia.Text = FormatNumber(0, 2)
    OptPCNao.Value = True
    OptRLNao.Value = True
    OptServicoEspNao.Value = True
    'Fim da inclusão
    CboRamoAtv.Text = ""
End Sub

'Desabilita/Habilita os campos em caso de inserção
Sub subDesabHabCampos(XHab As Boolean)
    lblIdentificacao.Enabled = XHab
    TxtIdentificacao.Enabled = XHab
    lblNomeGenerico.Enabled = XHab
    TxtGenerico.Enabled = XHab
    lblPercIPI.Enabled = XHab
    TxtPercIPI.Enabled = XHab
    LblEstMinimo.Enabled = XHab
    TxtEstMinimo.Enabled = XHab
    LblEstMaximo.Enabled = XHab
    TxtEstMaximo.Enabled = XHab
    LblReposicao.Enabled = XHab
    TxtReposicao.Enabled = XHab
    ChkInventario.Enabled = XHab
    LblDescricaoSucinta.Enabled = XHab
    TxtDescricao.Enabled = XHab
    TabMateriais.TabEnabled(1) = XHab
    CmdGravar.Enabled = XHab
    LblLocalizacao.Enabled = XHab
    TxtLocalizacao.Enabled = XHab
    'Inclusão dos campos por Filipe Roger 29/10/2015
    TxtValorReferencia.Enabled = XHab
    'Fim da inclusão
    CboRamoAtv.Enabled = XHab
End Sub

'Preenche campos
Sub subPreencheCampos()
    XGT_SQL = "SELECT * FROM ConsGenMateriais WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & _
    "' AND mate_cd_Reduzido = " & Chave
    SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
    
    LblCodReduzido.Caption = FunCodigoReduzido(FunNulo(XFO_MATERIAIS!CodigoReduzido.Value))
    MskCategoria.PromptInclude = False
    MskCategoria.Text = FunNulo(XFO_MATERIAIS!cate_cd_estruturado.Value)
    MskCategoria.PromptInclude = True
    CboCategoria.BoundText = FunNulo(XFO_MATERIAIS!cate_cd_estruturado.Value)
    TxtCodigoInsumo.Text = FunNulo(XFO_MATERIAIS!mate_cd_Estoque.Value)
    LblCodigoEstoque.Caption = FunNulo(XFO_MATERIAIS!CodEstoque)
    TxtIdentificacao.Text = FunNulo(XFO_MATERIAIS!mate_tx_NomeBase.Value)
    TxtGenerico.Text = FunNulo(XFO_MATERIAIS!mate_tx_NomeGenerico.Value)
    TxtPercIPI.Text = FormatNumber(FunNuloVal(XFO_MATERIAIS!mate_nr_percipi.Value), 2)
    TxtLocalizacao.Text = FunNulo(XFO_MATERIAIS!slma_Tx_Local.Value)
    TxtEstMinimo.Text = FormatNumber(FunNuloVal(XFO_MATERIAIS!slma_vl_EstoqueMinimo.Value), 2)
    TxtEstMaximo.Text = FormatNumber(FunNuloVal(XFO_MATERIAIS!slma_vl_EstoqueMaximo.Value), 2)
    TxtReposicao.Text = FormatNumber(FunNuloVal(XFO_MATERIAIS!slma_vl_PontoReposicao.Value), 2)
    txtLembrete.Text = FunNulo(XFO_MATERIAIS!mate_tx_lembrete.Value)
    
    'Inclusão dos campos por Filipe Roger 29/10/2015
    TxtValorReferencia.Text = FormatNumber(FunNuloVal(XFO_MATERIAIS!mate_vl_ValorReferencia.Value), 2)
        
    If FunNulo(XFO_MATERIAIS!mate_tx_RequisitoLegal.Value) = "S" Then
        OptRLSim.Value = True
    Else
        OptRLNao.Value = True
    End If
    
    If FunNulo(XFO_MATERIAIS!mate_tx_PassivelContrato.Value) = "S" Then
        OptPCSim.Value = True
    Else
        OptPCNao.Value = True
    End If
    
    'Fim da inclusão
    
    If FunNulo(XFO_MATERIAIS!slma_bl_inventario.Value) = "S" Then
        ChkInventario.Value = 1
    Else
        ChkInventario.Value = 0
    End If
    
    TxtDescricao.Text = FunNulo(XFO_MATERIAIS!mate_tx_descricao.Value)
    TxtCodOrcamento.Text = FunNulo(XFO_MATERIAIS!mate_tx_CodOrcamento.Value)
    'CboRamoAtv.BoundText = FunNulo(XFO_MATERIAIS!raat_cd_ramoatividade.Value)
    
    If FunNulo(XFO_MATERIAIS!mate_tx_ServicoEspecializado.Value) = "S" Then
        OptServicoEspSim.Value = True
        txtEmailAlerta.Text = FunNulo(XFO_MATERIAIS!mate_tx_EmailAlerta.Value)
    Else
        OptServicoEspNao.Value = True
    End If
    
    subAlimentaGrid Chave
    'MskCategoria.Enabled = False
    'CboCategoria.Enabled = False
    'CmdLimparCategoria.Enabled = False
    

End Sub
'Gravação de registro
Private Sub CmdGravar_Click()
    Dim XLT_SQL As String
    Dim XLT_INVENTARIO As String
    Dim XLT_PASSIVELCONTRATO As String
    Dim XLT_REQUISITOLEGAL As String
    Dim XLT_SERVESPECIALIZADO As String
    
    'On Error GoTo TrataErro
    
    If funChecarCampos Then Exit Sub

    Conexao.BeginTrans
    
    If XInserir = "I" Then
        If TxtCodigoInsumo.Text = "" Then
            'Seleciona o Ultimo codigo de estoque do material
            XLT_SQL = "SELECT MAX(mate_cd_Estoque) AS mate_cd_Estoque FROM Materiais WHERE cate_cd_Categoria = " & _
                      DatCategorias.Recordset!cate_cd_categoria.Value
            SubQOpenRecordset XFO_MATERIAIS, XLT_SQL, Estatico
                                
            If IsNull(XFO_MATERIAIS!mate_cd_Estoque.Value) Then
                TxtCodigoInsumo.Text = "0001"
            Else
                TxtCodigoInsumo.Text = Format(Val(XFO_MATERIAIS!mate_cd_Estoque.Value) + 1, "0000")
            End If
        
            XFO_MATERIAIS.Close
        End If
        
        'Abre o banco de Dados
        XLT_SQL = "SELECT * FROM materiais WHERE mate_cd_reduzido = -1"
        SubQOpenRecordset XFO_MATERIAIS, XLT_SQL, Dinamico
        XFO_MATERIAIS.AddNew
        
        'Os campos que só serão gravados uma vez podem ser colocados aqui
        MskCategoria.PromptInclude = True
        XFO_MATERIAIS!cate_cd_categoria.Value = FunNulo(DatCategorias.Recordset!cate_cd_categoria.Value)
    Else    'Alteração
        SubQOpenRecordset XFO_MATERIAIS, "SELECT * FROM materiais WHERE mate_cd_reduzido = " & _
        XFL_CODIGOMATERIAL, Dinamico
    End If
    
    'Atualiza o ultimo codigo de estoque na categoria
    XLT_SQL = "UPDATE Categorias SET Categorias.cate_cd_UltCodEstoque = '" & _
              Format(TxtCodigoInsumo.Text, "0000") & _
              "' WHERE Categorias.cate_cd_Categoria=" & _
              DatCategorias.Recordset!cate_cd_categoria.Value
    Conexao.Execute XLT_SQL
    
    XFO_MATERIAIS!mate_tx_NomeBase = FunNulo(TxtIdentificacao.Text)
    XFO_MATERIAIS!mate_tx_NomeGenerico = FunNulo(TxtGenerico.Text)
    XFO_MATERIAIS!mate_nr_percipi = CDbl(FunNuloVal(TxtPercIPI.Text))
    XFO_MATERIAIS!mate_tx_descricao = FunNulo(TxtDescricao.Text)
    XFO_MATERIAIS!mate_tx_CodOrcamento = FunNulo(TxtCodOrcamento.Text)
    XFO_MATERIAIS!mate_cd_Estoque = TxtCodigoInsumo.Text
    XFO_MATERIAIS!cate_cd_categoria = FunNulo(DatCategorias.Recordset!cate_cd_categoria.Value)
    XFO_MATERIAIS!mate_tx_lembrete = funNull(txtLembrete.Text)
    'XFO_MATERIAIS!raat_cd_ramoatividade = funNull(CboRamoAtv.BoundText)
    
    'Inclusão dos campos por Filipe Roger 29/10/2015
    XFO_MATERIAIS!mate_vl_ValorReferencia = funNull(TxtValorReferencia.Text)
    
    If OptRLSim Then
      XLT_REQUISITOLEGAL = "S"
    Else
      XLT_REQUISITOLEGAL = "N"
    End If
    
    If OptPCSim Then
      XLT_PASSIVELCONTRATO = "S"
    Else
      XLT_PASSIVELCONTRATO = "N"
    End If
    
    XFO_MATERIAIS!mate_tx_RequisitoLegal = XLT_REQUISITOLEGAL
    XFO_MATERIAIS!mate_tx_PassivelContrato = XLT_PASSIVELCONTRATO
    'Fim da inclusão
    
    If (PControleOrcamentoObra) Then
        XFO_MATERIAIS!tiin_id_TipoInsumo.Value = FunNulo(DatTipoInsumo.Recordset!tiin_id_TipoInsumo.Value)
    End If
    
    If OptServicoEspSim Then
      XLT_SERVESPECIALIZADO = "S"
    Else
      XLT_SERVESPECIALIZADO = "N"
    End If
    
    XFO_MATERIAIS!mate_tx_ServicoEspecializado = XLT_SERVESPECIALIZADO
    XFO_MATERIAIS!mate_tx_EmailAlerta = FunNulo(txtEmailAlerta.Text)
    
    XFO_MATERIAIS.Update
    XFL_CODIGOMATERIAL = XFO_MATERIAIS!mate_cd_Reduzido
    Chave = XFL_CODIGOMATERIAL
    XFO_MATERIAIS.Close
    
    'Colocar esta condição se precisar setar o registro criado por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If (XInserir = "I" Or XInserir = "A") Then ' 02/02/09 - Patrícia. Anterior: XInserir = "I"
        XGT_SQL = "UPDATE Materiais SET mate_nr_Digito =" & _
                  FunDigMaterial(Format(XFL_CODIGOMATERIAL, "00000")) & _
                  " WHERE mate_cd_Reduzido = " & Chave
        Conexao.Execute XGT_SQL
    End If

    'inclui informações na tabela de saldo do material
    If ChkInventario.Value = 0 Then
        XLT_INVENTARIO = "N"
    Else
        XLT_INVENTARIO = "S"
    End If

    If XInserir = "I" Then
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
                       "CentroResultados.cere_cd_Pcr, " & Chave & ", " & _
                       "0, 0, " & _
                       "0, 0, " & _
                       "0, " & _
                       "0, 0, " & _
                       "0, '" & XLT_INVENTARIO & "', " & _
                       Str(CDbl(TxtEstMinimo.Text)) & ", " & Str(CDbl(TxtEstMaximo.Text)) & ", " & _
                       Str(CDbl(TxtReposicao.Text)) & ", '" & FunNulo(TxtLocalizacao.Text) & "' " & _
                    "From CentroResultados WHERE CentroResultados.cere_bl_ContrAlmoxarifado='S'"
        Conexao.Execute XLT_SQL
    Else
        'atualiza valores na tabela de saldo de material
        XLT_SQL = "SELECT * FROM SaldoMateriais WHERE mate_cd_Reduzido = " & Chave & _
                  "AND cere_cd_Pcr = '" & XFL_ALMOXARIFADO & "'"
        SubQOpenRecordset XFO_MATERIAIS, XLT_SQL, Dinamico
        XFO_MATERIAIS!slma_bl_inventario = XLT_INVENTARIO
        XFO_MATERIAIS!slma_vl_EstoqueMinimo = FormatNumber(TxtEstMinimo.Text, 2)
        XFO_MATERIAIS!slma_vl_EstoqueMaximo = FormatNumber(TxtEstMaximo.Text, 2)
        XFO_MATERIAIS!slma_vl_PontoReposicao = FormatNumber(TxtReposicao.Text, 2)
        XFO_MATERIAIS!slma_Tx_Local = FunNulo(TxtLocalizacao.Text)
        XFO_MATERIAIS.Update
        XFO_MATERIAIS.Close
    End If
    
    'Gravar dados da unidade de fornecimento
    TDBGrid1.MoveFirst
    Do While Not TDBGrid1.EOF
        If TDBGrid1.Columns("Situacao").Text = "E" Then
            Sql = "DELETE FROM UnidadesFornecimento WHERE mate_cd_reduzido = " & _
                  XFL_CODIGOMATERIAL & " AND unfo_cd_UnidadeFornecimento='" & _
                  TDBGrid1.Columns(0).Text & "'"
            Conexao.Execute Sql
        Else    'inclui/altera de unidade
                'verifica se registro existe
            XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                        "WHERE mate_cd_reduzido = " & CStr(XFL_CODIGOMATERIAL) & " AND " & _
                              "unfo_cd_UnidadeFornecimento = '" & TDBGrid1.Columns(0).Text & "'"
            SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Dinamico
            'inclusao
            If XFO_MATERIAIS.EOF Then
                XFO_MATERIAIS.AddNew
                XFO_MATERIAIS!mate_cd_Reduzido.Value = XFL_CODIGOMATERIAL
                XFO_MATERIAIS!unfo_cd_UnidadeFornecimento.Value = TDBGrid1.Columns(0).Value
            End If
            XFO_MATERIAIS!unfo_vl_unidadepadrao.Value = CDbl(TDBGrid1.Columns(1).Value)
            XFO_MATERIAIS!unfo_bl_UnidadePadrao = TDBGrid1.Columns(2).Value
            XFO_MATERIAIS!unfo_vl_unidadeFornecimento = CDbl(TDBGrid1.Columns(3).Value)
            XFO_MATERIAIS!unfo_bl_UnidadeFornecimento = TDBGrid1.Columns(4).Value
            XFO_MATERIAIS.Update
            XFO_MATERIAIS.Close
        End If
        TDBGrid1.MoveNext
    Loop
    XGV_MATERIAIS = XFL_CODIGOMATERIAL
    Conexao.CommitTrans

    TelaMateriais.Adodc1.Refresh
    Unload Me

    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
End Sub

'Quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmMateriais
    Formulario.Top = 1000
    Formulario.Left = 0
    TabMateriais.Tab = 0
    If MskCategoria.Enabled Then
        MskCategoria.SetFocus
    End If
End Sub

'Checagem de campos
Function funChecarCampos() As Boolean
    
    Dim XLI_INDICE As Integer
    Dim XLB_Controle As Boolean
    Dim XLB_Fornecimento As Boolean
    Dim XLO_CHECK As ADODB.Recordset
    Dim XLT_SQL As String
    
    funChecarCampos = True
    If FunObrigatorioMSK(MskCategoria, "A Categoria é Obrigatória") Then Exit Function
    If FunObrigatorioTXT(TxtIdentificacao, "A Identificação é Obrigatória") Then Exit Function
    If FunObrigatorioTXT(TxtGenerico, "O Nome Genérico é Obrigatória") Then Exit Function
    If (PControleOrcamentoObra) Then
        If FunObrigatorioMSK(mskTipoInsumo, "O Tipo do Insumo é Obrigatório") Then Exit Function
    End If
    
    If DatCategorias.Recordset("cate_cd_UltNivel") <> pCategoriaNivel Then
      MsgBox "A categoria do material deve ser analítica!", vbCritical, "ATENÇÃO"
      Exit Function
    End If
    
    'Checar se já existe Material cadastrado com esta Identificação ou Nome Genérico
    If XInserir = "I" Then
        XLT_SQL = "SELECT * FROM Materiais WHERE mate_tx_NomeBase = '" & TxtIdentificacao.Text & "'"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            MsgBox "Já existe Material cadastrado com esta Identificação.", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
        XLT_SQL = "SELECT * FROM Materiais WHERE mate_tx_NomeGenerico = '" & TxtGenerico.Text & "'"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            MsgBox "Já existe Material cadastrado com este Nome Genérico.", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If
    
    If Not IsNumeric(TxtPercIPI.Text) Then
        MsgBox "O Valor do Percentual de IPI tem de ser Númerico", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    
    If Not IsNumeric(TxtEstMinimo.Text) Then
        MsgBox "O Valor do Estoque minimo tem de ser Númerico", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    
    If Not IsNumeric(TxtEstMaximo.Text) Then
        MsgBox "O Valor do Estoque Maximo tem de ser Númerico", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    
    If Not IsNumeric(TxtReposicao.Text) Then
        MsgBox "O Valor do Ponto de Reposição tem de ser Númerico", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    
    'Inclusão dos campos por Filipe Roger 29/10/2015
    If Not IsNumeric(TxtValorReferencia.Text) Then
        MsgBox "O Valor da Referência tem de ser Númerico", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If
    'Fim da inclusão
    
    'VERIFICA SE FOI SELECIONADO UMA UNIDADE DE CONTROLE PADRAO
    XLB_Controle = False
    For XLI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
        If VFX_UNIDADE(XLI_INDICE, 2) = "S" Then
            XLB_Controle = True
        End If
    Next
    
    If Not XLB_Controle Then
        MsgBox "É necessário indicar uma Unidade de Controle Padrão", vbCritical, "ATENÇAO"
        Exit Function
    End If
    
    'VERIFICA SE FOI SELECIONADO UMA UNIDADE DE Fornecimento PADRAO
    XLB_Fornecimento = False
    For XLI_INDICE = 0 To VFX_UNIDADE.UpperBound(1)
        If VFX_UNIDADE(XLI_INDICE, 4) = "S" Then
            XLB_Fornecimento = True
        End If
    Next
    
    If Not XLB_Fornecimento Then
        MsgBox "É necessário indicar uma Unidade de Fornecimento Padrão", vbCritical, "ATENÇAO"
        Exit Function
    End If
    
    If OptServicoEspSim.Value And txtEmailAlerta.Text = "" Then
        MsgBox "É necessário informar um e-mail de alerta!", vbCritical, "ATENÇAO"
        Exit Function
    End If
    
    funChecarCampos = False
End Function

Private Sub Form_Unload(Cancel As Integer)
    If Not XFO_MATERIAIS Is Nothing Then
        If (XFO_MATERIAIS.State <> ADODB.ObjectStateEnum.adStateClosed) Then
            XFO_MATERIAIS.Close
        End If
    End If
    Set XFO_MATERIAIS = Nothing
End Sub

Private Sub MskCategoria_GotFocus()
    subSelecionaMSK MskCategoria
    TabMateriais.Tab = 0
End Sub

'Quando perde o focu
Private Sub MskCategoria_LostFocus()
    MskCategoria.PromptInclude = False
    If MskCategoria.Text <> "" Then
        MskCategoria.PromptInclude = True
        CboCategoria.BoundText = MskCategoria.Text
        If CboCategoria.Text = "" Then
            MsgBox "Não existe item de Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskCategoria.SetFocus
        Else
            subDesabHabCampos True
        End If
    Else
        CboCategoria.Text = ""
    End If
    MskCategoria.PromptInclude = True
End Sub

Private Sub MskTipoInsumo_LostFocus()
    mskTipoInsumo.PromptInclude = False
    If mskTipoInsumo.Text <> "" Then
        mskTipoInsumo.PromptInclude = False
        cboTipoInsumo.BoundText = mskTipoInsumo.Text
        If cboTipoInsumo.Text = "" Then
            MsgBox "Não existe Tipo de Insumo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            mskTipoInsumo.SetFocus
        Else
            subDesabHabCampos True
        End If
    Else
        cboTipoInsumo.Text = ""
    End If
    mskTipoInsumo.PromptInclude = False
End Sub

Private Sub OptServicoEspNao_Click(Value As Integer)
    txtEmailAlerta.Enabled = False
    txtEmailAlerta.BackColor = &H8000000F
    txtEmailAlerta.Text = ""
End Sub

Private Sub OptServicoEspSim_Click(Value As Integer)
    txtEmailAlerta.Enabled = True
    txtEmailAlerta.BackColor = &H80000005
End Sub

Private Sub TabMateriais_GotFocus()
    If TabMateriais.Tab = 0 Then
        If MskCategoria.Enabled Then
            MskCategoria.SetFocus
        Else
            If TxtIdentificacao.Enabled Then
                TxtIdentificacao.SetFocus
            End If
        End If
    End If
End Sub

Private Sub TDBGrid1_DblClick()
'    CmdPadraoUnidade_Click
End Sub

Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub

Private Sub TDBGrid1_GotFocus()
    TabMateriais.Tab = 1
End Sub

'Exibe o código de estoque do material
Private Sub TxtCodigoInsumo_LostFocus()
    Dim XLT_SQL As String
        
    TxtCodigoInsumo.Text = Format(TxtCodigoInsumo.Text, "0000")
    
    If TxtCodigoInsumo.Text <> "" And TxtCodigoInsumo.Text <> Right(LblCodigoEstoque.Caption, 4) Then
        XLT_SQL = "SELECT mate_tx_NomeBase FROM Materiais WHERE cate_cd_categoria = " & _
                DatCategorias.Recordset!cate_cd_categoria.Value & _
                " AND mate_cd_Estoque = " & TxtCodigoInsumo.Text
                          
        SubQOpenRecordset XFO_MATERIAIS, XLT_SQL, Estatico
        
        If XFO_MATERIAIS.EOF Then
            LblCodigoEstoque.Caption = MskCategoria.Text & "." & TxtCodigoInsumo.Text
        Else
            MsgBox "Esse código pertence ao material " & XFO_MATERIAIS!mate_tx_NomeBase & ".", vbInformation + vbOKOnly, "ATENÇÃO"
            TxtCodigoInsumo.SetFocus
            LblCodigoEstoque.Caption = ""
        End If
        
        XFO_MATERIAIS.Close
    
    ElseIf XInserir = "A" And TxtCodigoInsumo.Text = "" Then
        TxtCodigoInsumo.Text = Right(LblCodigoEstoque.Caption, 4)
        
    ElseIf XInserir = "I" And TxtCodigoInsumo.Text = "" Then
        LblCodigoEstoque.Caption = ""
    End If
   
End Sub

Private Sub TxtEstMaximo_GotFocus()
    subSelecionaTXT TxtEstMaximo
End Sub

Private Sub TxtEstMaximo_LostFocus()
    If FunNulo(TxtEstMaximo.Text) = "" Then
        TxtEstMaximo.Text = FormatNumber(0, 2)
    Else
        If IsNumeric(TxtEstMaximo.Text) Then
            TxtEstMaximo.Text = FormatNumber(TxtEstMaximo.Text, 2)
        End If
    End If
End Sub

Private Sub TxtEstMinimo_GotFocus()
    subSelecionaTXT TxtEstMinimo
End Sub

Private Sub TxtEstMinimo_LostFocus()
    If FunNulo(TxtEstMinimo.Text) = "" Then
        TxtEstMinimo.Text = FormatNumber(0, 2)
    Else
        If IsNumeric(TxtEstMinimo.Text) Then
            TxtEstMinimo.Text = FormatNumber(TxtEstMinimo.Text, 2)
        End If
    End If
End Sub

Private Sub TxtGenerico_GotFocus()
    subSelecionaTXT TxtGenerico
End Sub

Private Sub TxtIdentificacao_GotFocus()
    subSelecionaTXT TxtIdentificacao
End Sub

Private Sub TxtIdentificacao_LostFocus()
    If XInserir = "I" Then
        If FunNulo(TxtGenerico.Text) = "" Then
            TxtGenerico.Text = TxtIdentificacao.Text
        End If
    End If
End Sub

Private Sub TxtPercIPI_GotFocus()
    subSelecionaTXT TxtPercIPI
End Sub

Private Sub TxtPercIPI_LostFocus()
    If FunNulo(TxtPercIPI.Text) = "" Then
        TxtPercIPI.Text = FormatNumber(0, 2)
    Else
        If IsNumeric(TxtPercIPI.Text) Then
            TxtPercIPI.Text = FormatNumber(TxtPercIPI.Text, 2)
        End If
    End If
End Sub

Private Sub TxtReposicao_GotFocus()
    subSelecionaTXT TxtReposicao
End Sub

Private Sub TxtReposicao_LostFocus()
    If FunNulo(TxtReposicao.Text) = "" Then
        TxtReposicao.Text = FormatNumber(0, 2)
    Else
        If IsNumeric(TxtReposicao.Text) Then
            TxtReposicao.Text = FormatNumber(TxtReposicao.Text, 2)
        End If
    End If
End Sub

Public Sub subAtualizaFator(XLD_VLPADRAO As Double, XLI_POSICAO As Integer, XLL_FATOR As Integer)
    'SELECIONA O VALOR PADRAO ATUAL
    Dim XLD_VLATUAL As Double
    TDBGrid1.MoveFirst
    Do While Not TDBGrid1.EOF
        If XLL_FATOR = 1 Then   'FATOR DE CONVERSAO DE CONTROLE
            XLD_VLATUAL = TDBGrid1.Columns("Fator de Conversão de Controle") / XLD_VLPADRAO
            If TDBGrid1.Bookmark <> XLI_POSICAO Then
                TDBGrid1.Columns("Fator de Conversão de Controle") = XLD_VLATUAL
            Else
                TDBGrid1.Columns("Fator de Conversão de Controle") = 1
            End If
        ElseIf XLL_FATOR = 2 Then  'FATOR DE CONVERSÃO DO FORNECIMENTO
            XLD_VLATUAL = TDBGrid1.Columns("Fator de Conversão Fornecimento") / XLD_VLPADRAO
            If TDBGrid1.Bookmark <> XLI_POSICAO Then
                TDBGrid1.Columns("Fator de Conversão Fornecimento") = XLD_VLATUAL
            Else
                TDBGrid1.Columns("Fator de Conversão Fornecimento") = 1
            End If
        End If
        TDBGrid1.MoveNext
    Loop
End Sub

Private Sub TxtUnidade_GotFocus()
    subSelecionaTXT TxtUnidade
End Sub

Private Sub TxtValorUnidade_GotFocus()
    subSelecionaTXT TxtValorUnidade
End Sub

Private Sub TxtValorUnidade_LostFocus()
    If IsNumeric(FunNuloVal(TxtValorUnidade.Text)) Then
        TxtValorUnidade.Text = FormatNumber(FunNuloVal(TxtValorUnidade.Text), 4)
    Else
        MsgBox "O Valor tem de ser Númerico", vbInformation + vbOKOnly, "ATENÇÃO"
    End If
End Sub

Private Sub TxtUnidade_LostFocus()
    If FunNulo(TxtUnidade.Text) <> "" Then
        TxtUnidade.Text = UCase(TxtUnidade.Text)
        LblNovaUnidade.Caption = "1 " & TxtUnidade.Text & " = "
    Else
        LblNovaUnidade.Caption = " = "
    End If
End Sub
'Inclusão dos campos por Filipe Roger 29/10/2015
Private Sub TxtValorReferencia_GotFocus()
    subSelecionaTXT TxtValorReferencia
End Sub

Private Sub TxtValorReferencia_LostFocus()
    If FunNulo(TxtValorReferencia.Text) = "" Then
        TxtValorReferencia.Text = FormatNumber(0, 2)
    Else
        If IsNumeric(TxtValorReferencia.Text) Then
            TxtValorReferencia.Text = FormatNumber(TxtValorReferencia.Text, 2)
        End If
    End If
End Sub
'Fim da inclusão

Public Sub subUnITemMovimento()
    Dim XLT_UNCONTROLE As String
    Dim XLT_UNFORNECEN As String
    
    XLT_UNCONTROLE = funUnPadrao(XFL_CODIGOMATERIAL)
    XLT_UNFORNECEN = FunUnForn(XFL_CODIGOMATERIAL)
    
    If XLT_UNCONTROLE <> "" And XLT_UNFORNECEN <> "" Then
        CmdUnidadeControle.Enabled = True
        CmdUnidadeFornecimento.Enabled = True
        'verifica se unidade possui movimento
        XGT_SQL = "SELECT * FROM ItensSaida WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNCONTROLE & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeControle.Enabled = False
        End If
        XFO_MATERIAIS.Close
        
        XGT_SQL = "SELECT * FROM ItensSaida WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNFORNECEN & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeFornecimento.Enabled = False
        End If
        XFO_MATERIAIS.Close
    
        XGT_SQL = "SELECT * FROM ItensSolicitacoes WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNCONTROLE & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeControle.Enabled = False
        End If
        XFO_MATERIAIS.Close
        
        XGT_SQL = "SELECT * FROM ItensSolicitacoes WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNFORNECEN & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeFornecimento.Enabled = False
        End If
        XFO_MATERIAIS.Close
    
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNCONTROLE & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeControle.Enabled = False
        End If
        XFO_MATERIAIS.Close
        
        XGT_SQL = "SELECT * FROM ItensEntrada WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNFORNECEN & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeFornecimento.Enabled = False
        End If
        XFO_MATERIAIS.Close
    
        XGT_SQL = "SELECT * FROM ItensRM WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNCONTROLE & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeControle.Enabled = False
        End If
        XFO_MATERIAIS.Close
        
        XGT_SQL = "SELECT * FROM ItensRM WHERE mate_cd_reduzido = " & _
                   XFL_CODIGOMATERIAL & " AND (unfo_cd_UnidadeFornecimento = '" & _
                   XLT_UNFORNECEN & "')"
        SubQOpenRecordset XFO_MATERIAIS, XGT_SQL, Estatico
        If Not XFO_MATERIAIS.EOF Then
            CmdUnidadeFornecimento.Enabled = False
        End If
        XFO_MATERIAIS.Close
    End If
End Sub
