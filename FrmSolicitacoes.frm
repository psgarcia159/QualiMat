VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSolicitacoes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Solicitação de Materiais"
   ClientHeight    =   5355
   ClientLeft      =   1125
   ClientTop       =   1950
   ClientWidth     =   9435
   Icon            =   "FrmSolicitacoes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5355
   ScaleWidth      =   9435
   ShowInTaskbar   =   0   'False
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
      Left            =   5250
      TabIndex        =   12
      Top             =   5025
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
      Left            =   2775
      TabIndex        =   11
      Top             =   5025
      Width           =   1365
   End
   Begin TabDlg.SSTab TabSolicitacoes 
      Height          =   4920
      Left            =   15
      TabIndex        =   22
      Top             =   30
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8678
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Solicitação"
      TabPicture(0)   =   "FrmSolicitacoes.frx":000C
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "PanSolicitacao"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Itens"
      TabPicture(1)   =   "FrmSolicitacoes.frx":0028
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "CmdAlterarUnidadeSSPanel1"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin Threed.SSPanel CmdAlterarUnidadeSSPanel1 
         Height          =   4455
         Left            =   105
         TabIndex        =   34
         Top             =   375
         Width           =   9195
         _Version        =   65536
         _ExtentX        =   16219
         _ExtentY        =   7858
         _StockProps     =   15
         Caption         =   "SSPanel1"
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CommandButton CmdExcluirItem 
            Caption         =   "&Excluir"
            Height          =   300
            Left            =   7965
            TabIndex        =   15
            Top             =   960
            Width           =   1110
         End
         Begin VB.CommandButton CmdAlterarItem 
            Caption         =   "&Alterar"
            Height          =   300
            Left            =   7965
            TabIndex        =   14
            Top             =   562
            Width           =   1110
         End
         Begin VB.CommandButton CmdInserirItem 
            Caption         =   "&Inserir"
            Height          =   300
            Left            =   7965
            TabIndex        =   13
            Top             =   165
            Width           =   1110
         End
         Begin Threed.SSPanel PanCadItem 
            Height          =   2325
            Left            =   510
            TabIndex        =   35
            Top             =   1230
            Visible         =   0   'False
            Width           =   7035
            _Version        =   65536
            _ExtentX        =   12409
            _ExtentY        =   4101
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
            Begin MSAdodcLib.Adodc DatCboUnidade 
               Height          =   330
               Left            =   1410
               Top             =   1455
               Visible         =   0   'False
               Width           =   2010
               _ExtentX        =   3545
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
               Caption         =   "DatCboUnidade"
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
            Begin MSAdodcLib.Adodc DatCboMaterial 
               Height          =   330
               Left            =   3390
               Top             =   930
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
               Caption         =   "DatCboMaterial"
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
            Begin Threed.SSPanel PanCategoria 
               Height          =   540
               Left            =   225
               TabIndex        =   38
               Top             =   195
               Width           =   6630
               _Version        =   65536
               _ExtentX        =   11695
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
               Begin MSAdodcLib.Adodc DatCboCategoria 
                  Height          =   330
                  Left            =   2700
                  Top             =   135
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
                  Caption         =   "DatCboCategoria"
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
               Begin MSDataListLib.DataCombo CboCategoria 
                  Bindings        =   "FrmSolicitacoes.frx":0044
                  Height          =   330
                  Left            =   1050
                  TabIndex        =   16
                  Top             =   105
                  Width           =   5100
                  _ExtentX        =   8996
                  _ExtentY        =   582
                  _Version        =   393216
                  Style           =   2
                  ListField       =   "COMBO"
                  BoundColumn     =   "cate_cd_Categoria"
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
               Begin Threed.SSCommand CmdLimparCategoria 
                  Height          =   300
                  Left            =   6150
                  TabIndex        =   54
                  Top             =   105
                  Width           =   390
                  _Version        =   65536
                  _ExtentX        =   688
                  _ExtentY        =   529
                  _StockProps     =   78
                  MouseIcon       =   "FrmSolicitacoes.frx":0062
                  Picture         =   "FrmSolicitacoes.frx":04B4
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
                  Height          =   210
                  Index           =   5
                  Left            =   1050
                  TabIndex        =   51
                  Top             =   2085
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   50
                  Top             =   2085
                  Width           =   795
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
                  Height          =   210
                  Index           =   4
                  Left            =   1050
                  TabIndex        =   49
                  Top             =   1779
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   48
                  Top             =   1779
                  Width           =   795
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
                  Height          =   210
                  Index           =   3
                  Left            =   1050
                  TabIndex        =   47
                  Top             =   1473
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   46
                  Top             =   1473
                  Width           =   795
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
                  Height          =   210
                  Index           =   2
                  Left            =   1050
                  TabIndex        =   45
                  Top             =   1167
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   44
                  Top             =   1167
                  Width           =   795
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
                  Height          =   210
                  Index           =   1
                  Left            =   1050
                  TabIndex        =   43
                  Top             =   861
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   42
                  Top             =   861
                  Width           =   795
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
                  Height          =   210
                  Index           =   0
                  Left            =   1050
                  TabIndex        =   41
                  Top             =   555
                  Width           =   5490
               End
               Begin VB.Label LblNivel 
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
                  Left            =   300
                  TabIndex        =   40
                  Top             =   555
                  Width           =   795
               End
               Begin VB.Label LblSelecao 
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
                  Height          =   210
                  Left            =   105
                  TabIndex        =   39
                  Top             =   165
                  Width           =   975
               End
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
               TabIndex        =   20
               Top             =   1830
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
               Left            =   5640
               TabIndex        =   21
               Top             =   1830
               Width           =   1140
            End
            Begin VB.TextBox TxtQuantidade 
               Height          =   315
               Left            =   5295
               MaxLength       =   10
               TabIndex        =   19
               Top             =   1335
               Width           =   1485
            End
            Begin MSDataListLib.DataCombo CboMaterial 
               Bindings        =   "FrmSolicitacoes.frx":05C6
               Height          =   315
               Left            =   1290
               TabIndex        =   17
               Top             =   870
               Width           =   5505
               _ExtentX        =   9710
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               ListField       =   "mate_tx_NomeBase"
               BoundColumn     =   "mate_cd_Reduzido"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo CboUnidade 
               Bindings        =   "FrmSolicitacoes.frx":05E3
               Height          =   315
               Left            =   1290
               TabIndex        =   18
               Top             =   1335
               Width           =   2070
               _ExtentX        =   3651
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               ListField       =   "unfo_cd_UnidadeFornecimento"
               BoundColumn     =   "unfo_cd_UnidadeFornecimento"
               Text            =   ""
            End
            Begin VB.Label LblUnidade 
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
               Left            =   465
               TabIndex        =   53
               Top             =   1350
               Width           =   825
            End
            Begin VB.Label LblMaterial 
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
               Left            =   480
               TabIndex        =   52
               Top             =   930
               Width           =   825
            End
            Begin VB.Label LblQuantidade 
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
               Left            =   4185
               TabIndex        =   36
               Top             =   1365
               Width           =   1095
            End
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   4155
            Left            =   75
            TabIndex        =   37
            Top             =   165
            Width           =   7770
            _ExtentX        =   13705
            _ExtentY        =   7329
            _LayoutType     =   4
            _RowHeight      =   20
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Material"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Unidade"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "General Number"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   80
            Columns(2)._MaxComboItems=   5
            Columns(2).ValueItems(0)._DefaultItem=   0
            Columns(2).ValueItems(0).Value=   "S"
            Columns(2).ValueItems(0).Value.vt=   8
            Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
            Columns(2).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
            Columns(2).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
            Columns(2).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
            Columns(2).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
            Columns(2).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
            Columns(2).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
            Columns(2).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
            Columns(2).ValueItems(0).DisplayValue.vt=   9
            Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(2).ValueItems(1)._DefaultItem=   0
            Columns(2).ValueItems(1).Value=   "N"
            Columns(2).ValueItems(1).Value.vt=   8
            Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
            Columns(2).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
            Columns(2).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
            Columns(2).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
            Columns(2).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
            Columns(2).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
            Columns(2).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(2).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
            Columns(2).ValueItems(1).DisplayValue.vt=   9
            Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(2).ValueItems.Count=   2
            Columns(2).Caption=   "Quantidade"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Situacao"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "CodReduzido"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "CodCategoria"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "CodEstruturado"
            Columns(6).DataField=   ""
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "UltNivel"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   8
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=8"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=8361"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=8281"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1057296"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=1905"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1826"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049105"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=1429"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1349"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2).AllowSizing=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1057298"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
            Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=265"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=185"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1049104"
            Splits(0)._ColumnProps(33)=   "Column(3).Visible=0"
            Splits(0)._ColumnProps(34)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1049104"
            Splits(0)._ColumnProps(41)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(42)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=1049104"
            Splits(0)._ColumnProps(49)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(52)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=1049104"
            Splits(0)._ColumnProps(57)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(60)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(61)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(62)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(63)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(64)=   "Column(7)._ColStyle=1049104"
            Splits(0)._ColumnProps(65)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(67)=   "Column(7).Order=8"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   0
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
            _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=66,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(33)  =   ":id=66,.wraptext=-1,.locked=-1"
            _StyleDefs(34)  =   "Splits(0).Columns(0).HeadingStyle:id=63,.parent=44,.alignment=2"
            _StyleDefs(35)  =   "Splits(0).Columns(0).FooterStyle:id=64,.parent=45"
            _StyleDefs(36)  =   "Splits(0).Columns(0).EditorStyle:id=65,.parent=47"
            _StyleDefs(37)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
            _StyleDefs(38)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44"
            _StyleDefs(39)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
            _StyleDefs(40)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
            _StyleDefs(41)  =   "Splits(0).Columns(2).Style:id=70,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(42)  =   ":id=70,.wraptext=-1,.locked=-1"
            _StyleDefs(43)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(44)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=45"
            _StyleDefs(45)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=47"
            _StyleDefs(46)  =   "Splits(0).Columns(3).Style:id=24,.parent=43"
            _StyleDefs(47)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
            _StyleDefs(48)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
            _StyleDefs(49)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
            _StyleDefs(50)  =   "Splits(0).Columns(4).Style:id=20,.parent=43"
            _StyleDefs(51)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=44"
            _StyleDefs(52)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=45"
            _StyleDefs(53)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=47"
            _StyleDefs(54)  =   "Splits(0).Columns(5).Style:id=28,.parent=43"
            _StyleDefs(55)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=44"
            _StyleDefs(56)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=45"
            _StyleDefs(57)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=47"
            _StyleDefs(58)  =   "Splits(0).Columns(6).Style:id=32,.parent=43"
            _StyleDefs(59)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=44"
            _StyleDefs(60)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=45"
            _StyleDefs(61)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=47"
            _StyleDefs(62)  =   "Splits(0).Columns(7).Style:id=58,.parent=43"
            _StyleDefs(63)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=44"
            _StyleDefs(64)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=45"
            _StyleDefs(65)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=47"
            _StyleDefs(66)  =   "Named:id=33:Normal"
            _StyleDefs(67)  =   ":id=33,.parent=0"
            _StyleDefs(68)  =   "Named:id=34:Heading"
            _StyleDefs(69)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(70)  =   ":id=34,.wraptext=-1"
            _StyleDefs(71)  =   "Named:id=35:Footing"
            _StyleDefs(72)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(73)  =   "Named:id=36:Selected"
            _StyleDefs(74)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(75)  =   "Named:id=37:Caption"
            _StyleDefs(76)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(77)  =   "Named:id=38:HighlightRow"
            _StyleDefs(78)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(79)  =   "Named:id=39:EvenRow"
            _StyleDefs(80)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(81)  =   "Named:id=40:OddRow"
            _StyleDefs(82)  =   ":id=40,.parent=33"
            _StyleDefs(83)  =   "Named:id=41:RecordSelector"
            _StyleDefs(84)  =   ":id=41,.parent=34"
            _StyleDefs(85)  =   "Named:id=42:FilterBar"
            _StyleDefs(86)  =   ":id=42,.parent=33"
         End
      End
      Begin Threed.SSPanel PanSolicitacao 
         Height          =   4410
         Left            =   -74895
         TabIndex        =   23
         Top             =   420
         Width           =   9165
         _Version        =   65536
         _ExtentX        =   16166
         _ExtentY        =   7779
         _StockProps     =   15
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtStatus 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   2175
            TabIndex        =   10
            Top             =   4035
            Width           =   6735
         End
         Begin Threed.SSPanel PanAutorizacao 
            Height          =   1590
            Left            =   210
            TabIndex        =   29
            Top             =   2355
            Width           =   8775
            _Version        =   65536
            _ExtentX        =   15478
            _ExtentY        =   2805
            _StockProps     =   15
            BackColor       =   13160660
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin VB.TextBox TxtJustificativaNAprov 
               Enabled         =   0   'False
               Height          =   600
               Left            =   120
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   9
               Top             =   900
               Width           =   8520
            End
            Begin VB.TextBox TxtAutorizador 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   315
               Left            =   2370
               TabIndex        =   7
               Top             =   225
               Width           =   4500
            End
            Begin VB.TextBox TxtDtAutorizacao 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   315
               Left            =   7380
               TabIndex        =   8
               Top             =   225
               Width           =   1230
            End
            Begin VB.CheckBox ChkNaoAutorizado 
               Caption         =   "Não Autorizado"
               ForeColor       =   &H8000000D&
               Height          =   255
               Left            =   135
               TabIndex        =   6
               Top             =   390
               Width           =   1485
            End
            Begin VB.CheckBox ChkAutorizado 
               Caption         =   "Autorizado"
               ForeColor       =   &H8000000D&
               Height          =   255
               Left            =   135
               TabIndex        =   5
               Top             =   75
               Width           =   1335
            End
            Begin VB.Label LblJustificativaNAprov 
               Caption         =   "Justificativa da Não Aprovação:"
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
               TabIndex        =   32
               Top             =   690
               Width           =   3465
            End
            Begin VB.Label LblAutorizador 
               Alignment       =   1  'Right Justify
               Caption         =   "Por:"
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
               Left            =   1935
               TabIndex        =   31
               Top             =   240
               Width           =   360
            End
            Begin VB.Label LblDtAutorizacao 
               Alignment       =   1  'Right Justify
               Caption         =   "Em:"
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
               Left            =   6795
               TabIndex        =   30
               Top             =   270
               Width           =   495
            End
         End
         Begin VB.TextBox TxtPCR 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   7485
            TabIndex        =   1
            Top             =   195
            Width           =   1470
         End
         Begin VB.TextBox TxtJustificativa 
            Height          =   885
            Left            =   1845
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   4
            Top             =   1365
            Width           =   7080
         End
         Begin VB.TextBox TxtSolicitante 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   1845
            TabIndex        =   0
            Top             =   180
            Width           =   3870
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   315
            Left            =   1845
            MaxLength       =   100
            TabIndex        =   3
            Top             =   975
            Width           =   7080
         End
         Begin MSComCtl2.DTPicker DtpDtSolicitacao 
            Height          =   330
            Left            =   1845
            TabIndex        =   2
            Top             =   570
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            Format          =   24444929
            CurrentDate     =   37391.7370601852
         End
         Begin VB.Label LblStatus 
            Alignment       =   1  'Right Justify
            Caption         =   "Status da Solicitação:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   150
            TabIndex        =   33
            Top             =   4095
            Width           =   1965
         End
         Begin VB.Label LblDtSolicitacao 
            Alignment       =   1  'Right Justify
            Caption         =   "Data da Solicitação:"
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
            Left            =   45
            TabIndex        =   28
            Top             =   585
            Width           =   1785
         End
         Begin VB.Label LblPCR 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   5925
            TabIndex        =   27
            Top             =   225
            Width           =   1530
         End
         Begin VB.Label lblSolicitante 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   210
            TabIndex        =   26
            Top             =   210
            Width           =   1620
         End
         Begin VB.Label lblDescricao 
            Alignment       =   1  'Right Justify
            Caption         =   "Descrição:"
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
            Left            =   255
            TabIndex        =   25
            Top             =   990
            Width           =   1575
         End
         Begin VB.Label LblJustificativa 
            Alignment       =   1  'Right Justify
            Caption         =   "Justificativa:"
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
            Left            =   180
            TabIndex        =   24
            Top             =   1365
            Width           =   1650
         End
      End
   End
   Begin MSAdodcLib.Adodc DatFabricantes 
      Height          =   375
      Left            =   2520
      Top             =   5400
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
End
Attribute VB_Name = "FrmSolicitacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFL_CODSOLICITACAO As Long     'Armazena a chave
'Variáveis para viabilizar utilização dos grids unbound
Dim VFV_ITENS As New XArray        'Vetor do grid de itens de uma solicitação
Dim XFT_UNIDADE As String          'I-Inserir, A-Alterar, E-Excluir
Dim XFL_SOLICITANTE As Long        'cOdigo do Solicitante para alteração
Dim XFL_PCR As Long                'Codigo do CR para alteração

Sub subAjustaPainelCategoria(XLL_CODCATEGORIA As String, XLI_NIVEIS As Integer)
    Dim XLI_X As Integer
    Dim XLI_CONTA As Integer
    Dim XLT_GRUPO As String
    Dim XLT_CARACTER As String
    Dim XLO_CATEGORIAS As Object
    Dim XLT_SQL As String
    Dim XLT_CATCONSULTA As String
    
    'Valores padrão
    PanCadItem.Height = 2325
    PanCadItem.Top = 1230
    PanCategoria.Height = 540
    LblMaterial.Top = 930
    CboMaterial.Top = 870
    LblUnidade.Top = 1350
    CboUnidade.Top = 1335
    LblQuantidade.Top = 1350
    TxtQuantidade.Top = 1335
    CmdConfirmarItem.Top = 1830
    CmdSairItem.Top = 1830
    
    XLL_CODCATEGORIA = Trim(XLL_CODCATEGORIA)
    XLT_GRUPO = ""
    XLI_CONTA = 1
    For XLI_X = 1 To Len(XLL_CODCATEGORIA)
        XLT_CARACTER = Mid(XLL_CODCATEGORIA, XLI_X, 1)
        If XLT_CARACTER <> "." Then
            XLT_GRUPO = XLT_GRUPO + XLT_CARACTER
        End If
        If (XLT_CARACTER = "." And XLI_CONTA < XLI_NIVEIS) Or XLI_X = Len(XLL_CODCATEGORIA) Then
            XLT_CATCONSULTA = Format(XLT_GRUPO, "!" & Replace(pCategoriaMascara, "9", "@"))
            XLT_SQL = funTrataSql("SELECT * FROM Categorias WHERE cate_cd_Estruturado = '" & XLT_CATCONSULTA & "'")
            subQOpenRecordset XLO_CATEGORIAS, XLT_SQL, Estatico
            If Not XLO_CATEGORIAS.EOF Then
                LblCategoria(XLI_CONTA - 1) = XLO_CATEGORIAS!cate_tx_descricao
            End If
            XLO_CATEGORIAS.Close
            XLI_CONTA = XLI_CONTA + 1
        End If
    Next
    PanCadItem.Height = PanCadItem.Height + (XLI_NIVEIS * 300)
    PanCadItem.Top = PanCadItem.Top - (XLI_NIVEIS * 150)
    LblMaterial.Top = LblMaterial.Top + (XLI_NIVEIS * 300)
    CboMaterial.Top = CboMaterial.Top + (XLI_NIVEIS * 300)
    LblUnidade.Top = LblUnidade.Top + (XLI_NIVEIS * 300)
    CboUnidade.Top = CboUnidade.Top + (XLI_NIVEIS * 300)
    LblQuantidade.Top = LblQuantidade.Top + (XLI_NIVEIS * 300)
    TxtQuantidade.Top = TxtQuantidade.Top + (XLI_NIVEIS * 300)
    CmdConfirmarItem.Top = CmdConfirmarItem.Top + (XLI_NIVEIS * 300)
    CmdSairItem.Top = CmdSairItem.Top + (XLI_NIVEIS * 300)
    PanCategoria.Height = PanCategoria.Height + (XLI_NIVEIS * 300)
End Sub
'alimenta o grid de unidades
Sub subAlimentaGrid(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
    XLT_SQL = "SELECT ItensSolicitacoes.*, Materiais.mate_tx_NomeBase, Categorias.cate_cd_Categoria, Categorias.cate_cd_Estruturado, Categorias.cate_cd_UltNivel FROM (Categorias INNER JOIN Materiais ON (Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria) AND (Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria)) INNER JOIN ItensSolicitacoes ON Materiais.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido WHERE soli_cd_codigo = " & XLV_CODIGO
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "unfo_cd_UnidadeFornecimento", _
                                         "itso_nr_Quantidade", "", "mate_cd_reduzido", _
                                         "cate_cd_Categoria", "cate_cd_Estruturado", _
                                         "cate_cd_UltNivel"), _
                    VFV_ITENS, FrmSolicitacoes.TDBGrid1
End Sub
'quando altera a categoria
Private Sub CboCategoria_Change()
    If CboCategoria.Text <> "" Then
        DatCboCategoria.Recordset.Bookmark = CboCategoria.SelectedItem
        subConectarControleDados DatCboMaterial, "SELECT Materiais.*, Categorias.cate_tx_Descricao, Categorias.cate_cd_Estruturado, Categorias.cate_cd_UltNivel FROM Categorias RIGHT JOIN Materiais ON Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria WHERE Materiais.cate_cd_Categoria = " & CboCategoria.BoundText, Estatico
        Call subAjustaPainelCategoria(DatCboCategoria.Recordset.Fields("cate_cd_Estruturado"), DatCboCategoria.Recordset.Fields("cate_cd_UltNivel"))
    End If
End Sub

Private Sub CboMaterial_Change()
    If CboMaterial.Text <> "" Then
        subConectarControleDados DatCboUnidade, "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & CboMaterial.BoundText, Estatico
        DatCboUnidade.Recordset.Find "unfo_bl_UnidadeFornecimento='S'"
        If Not DatCboUnidade.Recordset.EOF Then
            CboUnidade.BoundText = DatCboUnidade.Recordset.Fields("unfo_cd_UnidadeFornecimento")
            TxtQuantidade.SetFocus
        End If
    End If
End Sub

Private Sub ChkAutorizado_Click()
    If ChkAutorizado.Value = 1 Then
        If ChkNaoAutorizado.Value = 1 Then
            ChkNaoAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
    End If
End Sub

Private Sub ChkNaoAutorizado_Click()
    If ChkNaoAutorizado.Value = 1 Then
        If ChkAutorizado.Value = 1 Then
            ChkAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
        TxtJustificativaNAprov.Enabled = True
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
        TxtJustificativaNAprov.Enabled = False
    End If
End Sub


'altera unidade
Private Sub CmdAlterarItem_Click()
    If Len(Trim(TDBGrid1.Columns("Unidade").Text)) <> 0 Then
        XFT_UNIDADE = "A"
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        CboCategoria.BoundText = TDBGrid1.Columns("CodCategoria").Text
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Text
        CboUnidade.BoundText = TDBGrid1.Columns("Unidade").Text
        TxtQuantidade.Text = TDBGrid1.Columns("Quantidade").Text
        CboCategoria.Enabled = False
        CboMaterial.Enabled = False
        TxtQuantidade.SetFocus
        Call subAjustaPainelCategoria(TDBGrid1.Columns("CodEstruturado").Text, TDBGrid1.Columns("UltNivel").Text)
    End If
End Sub
'desabilita botoes de unidades
Sub subDesabilitaBotoes()
    CmdInserirItem.Enabled = False
    CmdAlterarItem.Enabled = False
    CmdExcluirItem.Enabled = False
End Sub

'grava Item
Private Sub CmdConfirmarItem_Click()
    
    'verifica informações
    If funObrigatorioCBO(CboMaterial, "A seleção do material é Obrigatório") Then Exit Sub
    If funObrigatorioCBO(CboUnidade, "A seleção da unidade de fornecimento é Obrigatório") Then Exit Sub
    If funObrigatorioTXT(TxtQuantidade, "A quantidade é Obrigatória") Then Exit Sub
    
    If XFT_UNIDADE = "I" Then
        subInsereRegistroVetor Array(CboMaterial.Text, CboUnidade.Text, _
                                     TxtQuantidade.Text, "I", CboMaterial.BoundText, _
                                     CboCategoria.BoundText, DatCboMaterial.Recordset.Fields("cate_cd_Estruturado"), _
                                     DatCboMaterial.Recordset.Fields("cate_cd_UltNivel")), _
                               VFV_ITENS, TDBGrid1
    ElseIf XFT_UNIDADE = "A" Then
        TDBGrid1.Columns("Material").Text = CboMaterial.Text
        TDBGrid1.Columns("Unidade").Text = CboUnidade.Text
        TDBGrid1.Columns("Quantidade").Text = TxtQuantidade.Text
        TDBGrid1.Columns("Situacao").Text = "A"
        TDBGrid1.Columns("CodReduzido").Text = CboMaterial.BoundText
        TDBGrid1.Columns("CodCategoria").Text = CboCategoria.BoundText
        TDBGrid1.Columns("CodEstruturado").Text = DatCboMaterial.Recordset.Fields("cate_cd_Estruturado")
        TDBGrid1.Columns("UltNivel").Text = DatCboMaterial.Recordset.Fields("cate_cd_UltNivel")
        TDBGrid1.Update
    End If
    PanCadItem.Enabled = False
    PanCadItem.Visible = False
    If VFV_ITENS(0, 0) <> Empty Then
        subHabilitaBotoes
    Else
        CmdInserirItem.Enabled = True
    End If
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
' Cancela operacao
Private Sub CmdDesistir_Click()
    Unload Me
End Sub
'exclui unidade
Private Sub CmdExcluirItem_Click()
    Dim XLO_ITENS As Object
    
    If Len(Trim(TDBGrid1.Columns("Material").Text)) <> 0 Then
        'Verifica se tem Pedido vinculado a este item
        subQOpenRecordset XLO_ITENS, "SELECT * FROM itensSolicitacoes WHERE soli_cd_Codigo = " & _
        XFL_CODSOLICITACAO & " AND mate_cd_reduzido = " & TDBGrid1.Columns("CodReduzido").Text & " AND pedi_cd_Pedido is not null", Estatico
        If Not XLO_ITENS.EOF Then
            MsgBox "Já existe um Pedido cadastrado para este Item da Solicitação, logo o mesmo não poderá ser excluído.", vbCritical, "ATENÇÃO"
            XLO_ITENS.Close
            Exit Sub
        End If
        XLO_ITENS.Close
        
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        If TDBGrid1.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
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
'habilita botoes de Itens
Sub subHabilitaBotoes()
    CmdInserirItem.Enabled = True
    CmdAlterarItem.Enabled = True
    CmdExcluirItem.Enabled = True
    Exit Sub
ErroHabilitaBotoes:
    funTrataErros (ComMensagem)
End Sub
'Preparar Insercao da unidade padrão
Private Sub CmdInserirItem_Click()
    XFT_UNIDADE = "I"
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    
    subConectarControleDados DatCboMaterial, "SELECT Materiais.*, Categorias.cate_tx_Descricao, Categorias.cate_cd_Estruturado, Categorias.cate_cd_UltNivel FROM Categorias RIGHT JOIN Materiais ON Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria", Estatico
    
    PanCadItem.Visible = True
    PanCadItem.Enabled = True
    CboCategoria.BoundText = ""
    CboMaterial.BoundText = ""
    CboUnidade.BoundText = ""
    TxtQuantidade.Text = ""
    Call subAjustaPainelCategoria("", 0)
    CboMaterial.SetFocus
End Sub

Private Sub CmdLimparCategoria_Click()
    CboCategoria.BoundText = ""
    Call subAjustaPainelCategoria("", 0)
    subConectarControleDados DatCboMaterial, "SELECT Materiais.*, Categorias.cate_tx_Descricao, Categorias.cate_cd_Estruturado, Categorias.cate_cd_UltNivel FROM Categorias RIGHT JOIN Materiais ON Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria", Estatico
End Sub

'sair da inclusão de unidades
Private Sub CmdSairItem_Click()
    PanCadItem.Visible = False
    PanCadItem.Enabled = False
    TDBGrid1.Enabled = True
    subHabilitaBotoes
    TDBGrid1.SetFocus
    Exit Sub
End Sub

'Carregando Formulario
Private Sub Form_Load()
    Set Formulario = FrmMateriais
    'carrega as categorias
    subConectarControleDados DatCboCategoria, "SELECT Categorias.*, (Categorias.cate_cd_Estruturado+' - '+Categorias.cate_tx_Descricao) AS COMBO FROM categorias", Estatico
    If XInserir = "I" Then
        XFL_CODSOLICITACAO = Chave
        subPrepararInsercao
        subHabilitaBotoes
        'Verificar habilitação do usuário para desabilitar painel de aprovação ou não
        If Not funVerifica_Permissao("FrmSolicitacoes", 4) Then
            PanAutorizacao.Visible = False
            TxtJustificativa.Height = 2550
        End If
    ElseIf XInserir = "A" Then
        XFL_CODSOLICITACAO = Chave
        subPreencheCampos
        subHabilitaBotoes
        'Verificar habilitação do usuário para desabilitar painel de aprovação ou não
        If Not funVerifica_Permissao("FrmSolicitacoes", 4) Then
            PanAutorizacao.Enabled = False
        End If
    End If
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    XFL_SOLICITANTE = func_cd_operador
    XFL_PCR = XGL_CODPCR
    TxtSolicitante.Text = XGT_USUARIO
    TxtPCR.Text = XGT_PCR
    DtpDtSolicitacao.Value = Format(Now(), "dd/mm/yyyy")
    TxtDescricao.Text = ""
    TxtJustificativa.Text = ""
    ChkAutorizado.Value = False
    ChkNaoAutorizado.Value = False
    TxtAutorizador.Text = ""
    TxtDtAutorizacao.Text = ""
    TxtJustificativaNAprov.Text = ""
    TxtStatus.Text = ""
    
    subAlimentaGrid 0
End Sub
'preenche campos
Sub subPreencheCampos()
    Dim XLT_STATUS As String
    'preenchimento dos campos
    XFL_SOLICITANTE = TelaSolicitacoes.Adodc1.Recordset.Fields("func_cd_Solicitante").Value
    XFL_PCR = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("cere_cd_PCR").Value)
    TxtSolicitante.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("Solicitante").Value)
    TxtPCR.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("cere_tx_Descricao").Value)
    DtpDtSolicitacao.Value = Format(funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_dt_Solicitacao").Value), "dd/mm/yyyy")
    TxtDescricao.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_tx_Descricao").Value)
    TxtJustificativa.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_me_Justificativa").Value)
    ChkAutorizado.Value = False
    ChkNaoAutorizado.Value = False
    XLT_STATUS = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_tx_Status").Value)
    If XLT_STATUS = "02" Then   'Solicitação Autorizada
        ChkAutorizado.Value = True
    ElseIf XLT_STATUS = "03" Then   'Solicitação NÃO Autorizada
        ChkNaoAutorizado.Value = True
    End If
    TxtAutorizador.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("Autorizador").Value)
    TxtDtAutorizacao.Text = Format(funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_dt_Autorizacao").Value), "dd/mm/yyyy")
    TxtJustificativaNAprov.Text = funNulo(TelaSolicitacoes.Adodc1.Recordset.Fields("soli_tx_DescNAprov").Value)
    TxtStatus.Text = XLT_STATUS
    
    subAlimentaGrid Chave
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
    Dim XLT_SQL As String
    Dim XLO_SOLICITACOES As Object

'    On Error GoTo TrataErro

    If funObrigatorioTXT(TxtDescricao, "A Descrição da Solicitação é Obrigatória") Then Exit Sub

    Conexao.BeginTrans

    If XInserir = "I" Then
        'Abre o banco de Dados
        subQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = -1", Dinamico
        XLO_SOLICITACOES.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        subQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = " & XFL_CODSOLICITACAO, Dinamico
    End If
    XLO_SOLICITACOES!cere_cd_Pcr = XFL_PCR
    XLO_SOLICITACOES!func_cd_Solicitante = XFL_SOLICITANTE
    XLO_SOLICITACOES!soli_dt_Solicitacao = Format(DtpDtSolicitacao.Value, "dd/mm/yyyy")
    XLO_SOLICITACOES!soli_tx_Descricao = funNulo(TxtDescricao.Text)
    XLO_SOLICITACOES!soli_me_Justificativa = funNulo(TxtJustificativa.Text)
    
    If ChkAutorizado.Value = True Or ChkNaoAutorizado.Value = True Then
        XLO_SOLICITACOES!func_cd_Autorizador = func_cd_operador
        XLO_SOLICITACOES!soli_dt_Retorno = Format(TxtDtAutorizacao.Text, "dd/mm/yyyy")
        XLO_SOLICITACOES!soli_tx_DescNAprov = funNulo(TxtJustificativaNAprov.Text)
    End If
    'Status 01 - Solicitação criada
    XLO_SOLICITACOES!soli_tx_Status = "01"
    If ChkAutorizado.Value = True Then
        'Status 02 - Solicitação Aprovada pelo gerente da área
        XLO_SOLICITACOES!soli_tx_Status = "02"
    ElseIf ChkNaoAutorizado.Value = True Then
        'Status 03 - Solicitação NÃO Aprovada pelo gerente da área
        XLO_SOLICITACOES!soli_tx_Status = "03"
    End If
    
    XLO_SOLICITACOES.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        XFL_CODSOLICITACAO = XLO_SOLICITACOES!soli_cd_codigo
        Chave = XLO_SOLICITACOES!soli_cd_codigo
'        XLO_SOLICITACOES.Update
    End If

    XLO_SOLICITACOES.Close

    'Gravar dados dos Itens
    subGravaManutencaoVetor "ItensSolicitacoes", Array("mate_cd_Reduzido", "unfo_cd_UnidadeFornecimento", "itso_nr_Quantidade", "soli_cd_Codigo"), Array("N", "T", "N", "N"), 4, Array(4, 1, 2), Str(Chave), VFV_ITENS, TDBGrid1, 3, Array(0, 3)
    
    Conexao.CommitTrans

'    TelaSolicitacoes.Adodc1.Refresh
    Unload Formulario

    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmSolicitacoes
End Sub
Private Sub TDBGrid1_DblClick()
'    CmdPadraoUnidade_Click
End Sub
Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
    'If TDBGrid1.Columns("Unidade Controle").CellValue(Bookmark) = "S" Then 'coluna padrao
    '    CellStyle.ForeColor = &H8000&
    'End If
    If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
        CellStyle.ForeColor = vbRed
    End If
End Sub
Private Sub TDBGrid1_GotFocus()
    TabSolicitacoes.Tab = 1
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub


Private Sub TxtQuantidade_LostFocus()
    If IsNumeric(TxtQuantidade.Text) Then
'        TxtQuantidade.Text = Format$(TxtQuantidade.Text, "##,##0.00")
    Else
        TxtQuantidade.Text = ""
    End If
End Sub


