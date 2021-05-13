VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSaidaMaterial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consumo"
   ClientHeight    =   6195
   ClientLeft      =   1140
   ClientTop       =   2220
   ClientWidth     =   9630
   Icon            =   "FrmSaidaMaterial.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   9630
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
      Left            =   3480
      TabIndex        =   34
      Top             =   5760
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
      Left            =   4800
      TabIndex        =   35
      Top             =   5760
      Width           =   1245
   End
   Begin MSAdodcLib.Adodc DatCrDestino 
      Height          =   330
      Left            =   240
      Top             =   5040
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
      Left            =   3120
      Top             =   5040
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
      Left            =   6000
      Top             =   5040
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
   Begin Threed.SSPanel PanCadItem 
      Height          =   2460
      Left            =   120
      TabIndex        =   19
      Top             =   1320
      Visible         =   0   'False
      Width           =   8955
      _Version        =   65536
      _ExtentX        =   15796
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
         Left            =   4680
         TabIndex        =   33
         Top             =   1980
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
         Left            =   3480
         TabIndex        =   32
         Top             =   1980
         Width           =   1140
      End
      Begin VB.TextBox TxtVlQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   7200
         TabIndex        =   30
         Top             =   840
         Width           =   1575
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   540
         Left            =   120
         TabIndex        =   20
         Top             =   120
         Width           =   8715
         _Version        =   65536
         _ExtentX        =   15372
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
            Bindings        =   "FrmSaidaMaterial.frx":000C
            Height          =   330
            Left            =   2760
            TabIndex        =   23
            Top             =   120
            Width           =   5460
            _ExtentX        =   9631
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
            Left            =   1800
            TabIndex        =   22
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
            Left            =   8280
            TabIndex        =   24
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaidaMaterial.frx":0027
            Picture         =   "FrmSaidaMaterial.frx":0479
         End
         Begin MSMask.MaskEdBox mskCodEmpreendimento 
            Height          =   315
            Left            =   1800
            TabIndex        =   51
            Top             =   1560
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   4
            Mask            =   "####"
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo cboEmpreendimento 
            Bindings        =   "FrmSaidaMaterial.frx":058B
            Height          =   330
            Left            =   2760
            TabIndex        =   52
            Top             =   1560
            Width           =   5460
            _ExtentX        =   9631
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "empd_tx_Nome"
            BoundColumn     =   "empd_cd_Empreendimento"
            Text            =   "CboEmpreendimento"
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
         Begin Threed.SSCommand cmdLimpaEmpreendimento 
            Height          =   315
            Left            =   8280
            TabIndex        =   53
            Top             =   1560
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaidaMaterial.frx":05AB
            Picture         =   "FrmSaidaMaterial.frx":09FD
         End
         Begin MSMask.MaskEdBox mskCodOrcamento 
            Height          =   315
            Left            =   1800
            TabIndex        =   55
            Top             =   1920
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   20
            Mask            =   "####################"
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo cboOrcamento 
            Bindings        =   "FrmSaidaMaterial.frx":0B0F
            Height          =   330
            Left            =   2760
            TabIndex        =   56
            Top             =   1920
            Width           =   5460
            _ExtentX        =   9631
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "orob_tx_Descricao"
            BoundColumn     =   "orob_id_OrcamentoObra"
            Text            =   "CboOrcamento"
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
         Begin Threed.SSCommand cmdLimpaOrcamento 
            Height          =   315
            Left            =   8280
            TabIndex        =   57
            Top             =   1920
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaidaMaterial.frx":0B2A
            Picture         =   "FrmSaidaMaterial.frx":0F7C
         End
         Begin MSMask.MaskEdBox mskCodEtapa 
            Height          =   315
            Left            =   1800
            TabIndex        =   59
            Top             =   2280
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   20
            Mask            =   "####################"
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo cboEtapa 
            Bindings        =   "FrmSaidaMaterial.frx":108E
            Height          =   330
            Left            =   2760
            TabIndex        =   60
            Top             =   2280
            Width           =   5460
            _ExtentX        =   9631
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "etap_tx_Descricao"
            BoundColumn     =   "etap_id_Etapa"
            Text            =   "CboEtapa"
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
         Begin Threed.SSCommand cmdLimpaEtapa 
            Height          =   315
            Left            =   8280
            TabIndex        =   61
            Top             =   2280
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmSaidaMaterial.frx":10A5
            Picture         =   "FrmSaidaMaterial.frx":14F7
         End
         Begin VB.Label lblEtapa 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Etapa:"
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
            TabIndex        =   58
            Top             =   2280
            Width           =   1575
         End
         Begin VB.Label lblOrcamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Orçamento:"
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
            TabIndex        =   54
            Top             =   1920
            Width           =   1575
         End
         Begin VB.Label lblEmpreendimento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Empreendimento:"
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
            TabIndex        =   50
            Top             =   1560
            Width           =   1575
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
            Left            =   1800
            TabIndex        =   47
            Top             =   3405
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
            Left            =   960
            TabIndex        =   46
            Top             =   3405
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
            Left            =   1800
            TabIndex        =   45
            Top             =   3105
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
            Left            =   960
            TabIndex        =   44
            Top             =   3105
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
            Left            =   1800
            TabIndex        =   43
            Top             =   2790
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
            Left            =   960
            TabIndex        =   42
            Top             =   2790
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
            Left            =   1800
            TabIndex        =   41
            Top             =   1170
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
            Left            =   960
            TabIndex        =   40
            Top             =   1170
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
            Left            =   1800
            TabIndex        =   39
            Top             =   855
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
            Left            =   960
            TabIndex        =   38
            Top             =   855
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
            Left            =   1800
            TabIndex        =   36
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
            Left            =   960
            TabIndex        =   37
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
            Left            =   960
            TabIndex        =   21
            Top             =   120
            Width           =   765
         End
      End
      Begin MSDataListLib.DataCombo CboUnidadeFornecimento 
         Bindings        =   "FrmSaidaMaterial.frx":1609
         Height          =   330
         Left            =   1920
         TabIndex        =   28
         Top             =   1200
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
      Begin VB.Label lblInformacaoAlmoxarifado 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "*Materiais com saldo no almoxarifado:"
         Height          =   195
         Left            =   120
         TabIndex        =   62
         Top             =   1680
         Width           =   8415
      End
      Begin VB.Label LblValorUnitario 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   330
         Left            =   7200
         TabIndex        =   48
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label LblSaldoTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   330
         Left            =   1920
         TabIndex        =   26
         Top             =   840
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
         TabIndex        =   25
         Top             =   915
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
         TabIndex        =   27
         Top             =   1275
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
         Left            =   6105
         TabIndex        =   31
         Top             =   1275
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
         Height          =   315
         Left            =   6090
         TabIndex        =   29
         Top             =   885
         Width           =   1050
      End
   End
   Begin Threed.SSFrame fraDevolucao 
      Height          =   5655
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9615
      _Version        =   65536
      _ExtentX        =   16960
      _ExtentY        =   9975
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
         TabIndex        =   9
         Top             =   960
         Width           =   1200
      End
      Begin MSComCtl2.DTPicker DtpDTMovimento 
         Height          =   315
         Left            =   5280
         TabIndex        =   11
         Top             =   960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   134152193
         CurrentDate     =   37410
      End
      Begin MSDataListLib.DataCombo CboCrDestino 
         Bindings        =   "FrmSaidaMaterial.frx":162E
         Height          =   315
         Left            =   3120
         TabIndex        =   6
         Top             =   600
         Width           =   5505
         _ExtentX        =   9710
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_PCR"
         Text            =   "CboCrDestino"
      End
      Begin MSMask.MaskEdBox MskCrDestino 
         Height          =   315
         Left            =   1800
         TabIndex        =   5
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
         TabIndex        =   7
         Top             =   600
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmSaidaMaterial.frx":1649
         Picture         =   "FrmSaidaMaterial.frx":1A9B
      End
      Begin Threed.SSFrame FraItens 
         Height          =   4215
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   9330
         _Version        =   65536
         _ExtentX        =   16457
         _ExtentY        =   7435
         _StockProps     =   14
         Caption         =   " Itens Consumo"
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
         Begin MSAdodcLib.Adodc DatEtapa 
            Height          =   330
            Left            =   5880
            Top             =   3360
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
            Caption         =   "DatEtapa"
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
         Begin MSAdodcLib.Adodc DatOrcamento 
            Height          =   330
            Left            =   3000
            Top             =   3360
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
            Caption         =   "DatOrcamento"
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
         Begin MSAdodcLib.Adodc DatEmpreendimento 
            Height          =   330
            Left            =   120
            Top             =   3360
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
            Caption         =   "DatEmpreendimento"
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
         Begin VB.CommandButton CmdEntrega 
            Caption         =   "E&ntregar"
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
            Left            =   8385
            TabIndex        =   49
            Top             =   1335
            Visible         =   0   'False
            Width           =   885
         End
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
            Left            =   8385
            TabIndex        =   17
            Top             =   615
            Width           =   885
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
            Left            =   8385
            TabIndex        =   18
            Top             =   975
            Width           =   885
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
            Left            =   8385
            TabIndex        =   16
            Top             =   255
            Width           =   885
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   3885
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   8265
            _ExtentX        =   14579
            _ExtentY        =   6853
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
            Columns(10).Caption=   "Data Entrega"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "QtdNormal"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "QtdDoado"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(13)._VlistStyle=   0
            Columns(13)._MaxComboItems=   5
            Columns(13).Caption=   "QtdConsignado"
            Columns(13).DataField=   ""
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(14)._VlistStyle=   0
            Columns(14)._MaxComboItems=   5
            Columns(14).Caption=   "CodEmpreendimento"
            Columns(14).DataField=   ""
            Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(15)._VlistStyle=   0
            Columns(15)._MaxComboItems=   5
            Columns(15).Caption=   "CodOrcamento"
            Columns(15).DataField=   ""
            Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(16)._VlistStyle=   0
            Columns(16)._MaxComboItems=   5
            Columns(16).Caption=   "CodEtapa"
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
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66065"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=24540316"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=5900"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=5821"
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
            Splits(0)._ColumnProps(36)=   "Column(4).Width=1799"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1720"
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
            Splits(0)._ColumnProps(90)=   "Column(10).Width=1535"
            Splits(0)._ColumnProps(91)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(92)=   "Column(10)._WidthInPix=1455"
            Splits(0)._ColumnProps(93)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(94)=   "Column(10)._ColStyle=66064"
            Splits(0)._ColumnProps(95)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(96)=   "Column(10).WrapText=1"
            Splits(0)._ColumnProps(97)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(98)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(99)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(100)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(101)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(102)=   "Column(11)._ColStyle=66064"
            Splits(0)._ColumnProps(103)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(104)=   "Column(11).WrapText=1"
            Splits(0)._ColumnProps(105)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(106)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(107)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(108)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(109)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(110)=   "Column(12)._ColStyle=66064"
            Splits(0)._ColumnProps(111)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(112)=   "Column(12).WrapText=1"
            Splits(0)._ColumnProps(113)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(114)=   "Column(12)._MinWidth=96097568"
            Splits(0)._ColumnProps(115)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(116)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(117)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(118)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(119)=   "Column(13)._ColStyle=66064"
            Splits(0)._ColumnProps(120)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(121)=   "Column(13).WrapText=1"
            Splits(0)._ColumnProps(122)=   "Column(13).Order=14"
            Splits(0)._ColumnProps(123)=   "Column(13)._MinWidth=96104928"
            Splits(0)._ColumnProps(124)=   "Column(14).Width=2725"
            Splits(0)._ColumnProps(125)=   "Column(14).DividerColor=0"
            Splits(0)._ColumnProps(126)=   "Column(14)._WidthInPix=2646"
            Splits(0)._ColumnProps(127)=   "Column(14)._EditAlways=0"
            Splits(0)._ColumnProps(128)=   "Column(14).AllowSizing=0"
            Splits(0)._ColumnProps(129)=   "Column(14)._ColStyle=66064"
            Splits(0)._ColumnProps(130)=   "Column(14).Visible=0"
            Splits(0)._ColumnProps(131)=   "Column(14).AllowFocus=0"
            Splits(0)._ColumnProps(132)=   "Column(14).Order=15"
            Splits(0)._ColumnProps(133)=   "Column(15).Width=2725"
            Splits(0)._ColumnProps(134)=   "Column(15).DividerColor=0"
            Splits(0)._ColumnProps(135)=   "Column(15)._WidthInPix=2646"
            Splits(0)._ColumnProps(136)=   "Column(15)._EditAlways=0"
            Splits(0)._ColumnProps(137)=   "Column(15).AllowSizing=0"
            Splits(0)._ColumnProps(138)=   "Column(15)._ColStyle=66064"
            Splits(0)._ColumnProps(139)=   "Column(15).Visible=0"
            Splits(0)._ColumnProps(140)=   "Column(15).AllowFocus=0"
            Splits(0)._ColumnProps(141)=   "Column(15).Order=16"
            Splits(0)._ColumnProps(142)=   "Column(16).Width=2725"
            Splits(0)._ColumnProps(143)=   "Column(16).DividerColor=0"
            Splits(0)._ColumnProps(144)=   "Column(16)._WidthInPix=2646"
            Splits(0)._ColumnProps(145)=   "Column(16)._EditAlways=0"
            Splits(0)._ColumnProps(146)=   "Column(16).AllowSizing=0"
            Splits(0)._ColumnProps(147)=   "Column(16)._ColStyle=66064"
            Splits(0)._ColumnProps(148)=   "Column(16).Visible=0"
            Splits(0)._ColumnProps(149)=   "Column(16).AllowFocus=0"
            Splits(0)._ColumnProps(150)=   "Column(16).Order=17"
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
            _StyleDefs(77)  =   "Splits(0).Columns(10).Style:id=32,.parent=43"
            _StyleDefs(78)  =   "Splits(0).Columns(10).HeadingStyle:id=29,.parent=44"
            _StyleDefs(79)  =   "Splits(0).Columns(10).FooterStyle:id=30,.parent=45"
            _StyleDefs(80)  =   "Splits(0).Columns(10).EditorStyle:id=31,.parent=47"
            _StyleDefs(81)  =   "Splits(0).Columns(11).Style:id=28,.parent=43"
            _StyleDefs(82)  =   "Splits(0).Columns(11).HeadingStyle:id=25,.parent=44"
            _StyleDefs(83)  =   "Splits(0).Columns(11).FooterStyle:id=26,.parent=45"
            _StyleDefs(84)  =   "Splits(0).Columns(11).EditorStyle:id=27,.parent=47"
            _StyleDefs(85)  =   "Splits(0).Columns(12).Style:id=58,.parent=43"
            _StyleDefs(86)  =   "Splits(0).Columns(12).HeadingStyle:id=55,.parent=44"
            _StyleDefs(87)  =   "Splits(0).Columns(12).FooterStyle:id=56,.parent=45"
            _StyleDefs(88)  =   "Splits(0).Columns(12).EditorStyle:id=57,.parent=47"
            _StyleDefs(89)  =   "Splits(0).Columns(13).Style:id=62,.parent=43"
            _StyleDefs(90)  =   "Splits(0).Columns(13).HeadingStyle:id=59,.parent=44"
            _StyleDefs(91)  =   "Splits(0).Columns(13).FooterStyle:id=60,.parent=45"
            _StyleDefs(92)  =   "Splits(0).Columns(13).EditorStyle:id=61,.parent=47"
            _StyleDefs(93)  =   "Splits(0).Columns(14).Style:id=82,.parent=43,.wraptext=0"
            _StyleDefs(94)  =   "Splits(0).Columns(14).HeadingStyle:id=79,.parent=44"
            _StyleDefs(95)  =   "Splits(0).Columns(14).FooterStyle:id=80,.parent=45"
            _StyleDefs(96)  =   "Splits(0).Columns(14).EditorStyle:id=81,.parent=47"
            _StyleDefs(97)  =   "Splits(0).Columns(15).Style:id=98,.parent=43,.wraptext=0"
            _StyleDefs(98)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=44"
            _StyleDefs(99)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=45"
            _StyleDefs(100) =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=47"
            _StyleDefs(101) =   "Splits(0).Columns(16).Style:id=102,.parent=43,.wraptext=0"
            _StyleDefs(102) =   "Splits(0).Columns(16).HeadingStyle:id=99,.parent=44"
            _StyleDefs(103) =   "Splits(0).Columns(16).FooterStyle:id=100,.parent=45"
            _StyleDefs(104) =   "Splits(0).Columns(16).EditorStyle:id=101,.parent=47"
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
      End
      Begin VB.Label LblCodCrOrigem 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         Height          =   315
         Left            =   3120
         TabIndex        =   3
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   7845
         TabIndex        =   13
         Top             =   960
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
         Left            =   6765
         TabIndex        =   12
         Top             =   1020
         Width           =   1005
      End
      Begin VB.Label LblDtSaida 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data:"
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
         Left            =   4695
         TabIndex        =   10
         Top             =   1020
         Width           =   480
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
         Left            =   180
         TabIndex        =   8
         Top             =   1020
         Width           =   1560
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
         TabIndex        =   4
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
         Height          =   315
         Left            =   1800
         TabIndex        =   2
         Top             =   240
         Width           =   1200
      End
   End
End
Attribute VB_Name = "FrmSaidaMaterial"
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
Dim XFF_MENORNORMAL         As Double       'armazenar o menor saldo NORMAL do material da data do movimento até a atual
Dim XFF_MENORDOADO          As Double       'armazenar o menor saldo DOADO do material da data do movimento até a atual
Dim XFF_MENORCONSIGNADO     As Double       'armazenar o menor saldo CONSIGNADO do material da data do movimento até a atual
Dim XFB_CHECASALDO          As Boolean      'Checar Saldo na gravação do registro
Dim XFI_IDEMPREENDIMENTO As Integer         'Armazena o código do empreendimento
Dim XFI_IDORCAMENTO As Integer              'Armazena o código do orçamento
Dim XFI_IDETAPA As Integer                  'Armazena o código do etapa

Private Sub CalculaSaldoMaterial()
On Error GoTo TrataErros
    
    Dim XLO_CUSTOMEDIO As New ADODB.Recordset
    Dim XLO_CATEGORIA   As ADODB.Recordset
    Dim XLF_SALDOATUAL As Double
    Dim XLF_SALDODIA As Double
    Dim XLO_ITENS As ADODB.Recordset
    Dim XLF_ITEMNORMAL       As Double
    Dim XLF_ITEMDOADO        As Double
    Dim XLF_ITEMCONSIGNADO   As Double
    Dim XLT_SQL As String
    
    If CboMaterial.Text <> "" Then

'DADOS DO MATERIAL
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000") & "-" & DatMateriais.Recordset!mate_nr_Digito.Value

'CATEGORIA
        XGT_SQL = "SELECT cate_cd_estruturado, cate_cd_UltNivel FROM Categorias WHERE cate_cd_Categoria = " & DatMateriais.Recordset!cate_cd_categoria.Value
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        SubAjustaPainelCategoria XLO_CATEGORIA!cate_cd_estruturado, XLO_CATEGORIA!cate_cd_UltNivel.Value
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
                XGT_SQL = "SELECT itsa_cd_NaturezaItem, itsa_vl_QuantSaida FROM ItensSaida WHERE sama_nr_ordem = " & Str(Chave) & _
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
        
        XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(Me.DtpDTMovimento.Value, NomeSgbd) & ", " & DatMateriais.Recordset!mate_cd_Reduzido.Value & ", " & CStr(PCodEmpresa)
        SubQOpenRecordset XLO_CUSTOMEDIO, XLT_SQL, Estatico
                
        If Not XLO_CUSTOMEDIO.EOF Then

            If CDbl(XLO_CUSTOMEDIO!CustoMedio) <> 0 And XGB_PQUALICONT = True Then
                LblValorUnitario.Caption = CDbl(XLO_CUSTOMEDIO!CustoMedio)
                
            ElseIf CDbl(XLO_CUSTOMEDIO!CustoMedio) >= 0 And XGB_PQUALICONT = False Then
                  LblValorUnitario.Caption = CDbl(XLO_CUSTOMEDIO!CustoMedio)
            ElseIf (CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) = 0) And XGB_PQUALICONT = True Then
                LblValorUnitario.Caption = ""
                MsgBox "Ocorreu um erro com o cálculo do custo médio e do saldo do material " & mskCodMaterial.Text & ". Entre em contato com o suporte. Essa operação foi cancelada. Se você estava lançando uma saída do material " & mskCodMaterial.Text & " em conjunto com outros materiais, não insira o material " & mskCodMaterial.Text & " na saída e você poderá continuar a operação", vbCritical, "ATENÇÃO"
                XLO_CUSTOMEDIO.Close
                Set XLO_CUSTOMEDIO = Nothing
                Exit Sub
            ElseIf (CDbl(XLO_CUSTOMEDIO!CustoMedio) = 0 And CDbl(XLO_CUSTOMEDIO!saldo) <> 0) And XGB_PQUALICONT = True Then
                LblValorUnitario.Caption = ""
                MsgBox "Ocorreu um erro com o cálculo do custo médio e do saldo do material " & mskCodMaterial.Text & ". Entre em contato com o suporte. Essa operação foi cancelada. Se você estava lançando uma saída do material " & mskCodMaterial.Text & " em conjunto com outros materiais, não insira o material " & mskCodMaterial.Text & " na saída e você poderá continuar a operação", vbCritical, "ATENÇÃO"
                XLO_CUSTOMEDIO.Close
                Set XLO_CUSTOMEDIO = Nothing
                Exit Sub
                
            End If
        Else
                LblValorUnitario.Caption = ""
                MsgBox "Não existem movimentações com o material " & mskCodMaterial.Text & " e o saldo desse material é zero, portanto não será possível dar saída desse material. Se você estava lançando uma saída do material " & mskCodMaterial.Text & " em conjunto com outros materiais, não insira o material " & mskCodMaterial.Text & " na saída e você poderá continuar a operação", vbCritical, "ATENÇÃO"
                XLO_CUSTOMEDIO.Close
                Set XLO_CUSTOMEDIO = Nothing
                Exit Sub
        End If
        XLO_CUSTOMEDIO.Close
        Set XLO_CUSTOMEDIO = Nothing
                
        
        'LblValorUnitario.Caption = FunValSaldoCMMaterial(XFT_CODALMOXARIFADO, DatMateriais.Recordset!mate_cd_Reduzido.Value, 5, DtpDTMovimento.Value)
        'LblValorUnitario.Caption = FunFormtCasaDesc(LblValorUnitario.Caption, 0)

'unidades de Fornecimento
        XFT_UNIITEM = ""
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset!mate_cd_Reduzido.Value
        subConectarControleDadosNV DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao = 'S'"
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
        'LblValorUnitario.Caption = FunFormtCasaDesc("0", 0)
        LblValorUnitario.Enabled = False
        CmdConfirmarItem.Enabled = False
    End If
    
    Exit Sub
TrataErros:
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Sub subPrepararPainel()
'PREPARA PAINEL INFORMATIVO DO MATERIAL
'Valores padrão
    If PControleOrcamentoObra Then
        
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
        CmdConfirmarItem.Top = 1800
        CmdSairItem.Top = 1800
        PanCadItem.Height = PanCadItem.Height + (6 * 420)
        PanCadItem.Top = PanCadItem.Top - (6 * 150)
        PanCategoria.Height = PanCategoria.Height + (6 * 365)
        LblSaldo.Top = LblSaldo.Top + (6 * 365)
        LblSaldoTotal.Top = LblSaldoTotal.Top + (6 * 365)
        LblUnidade.Top = LblUnidade.Top + (6 * 365)
        CboUnidadeFornecimento.Top = CboUnidadeFornecimento.Top + (6 * 365)
        LblQuantidade.Top = LblQuantidade.Top + (6 * 365)
        TxtVlQuantidade.Top = TxtVlQuantidade.Top + (6 * 365)
        LblVlUnitario.Top = LblVlUnitario.Top + (6 * 365)
        LblValorUnitario.Top = LblValorUnitario.Top + (6 * 365)
        lblInformacaoAlmoxarifado.Top = lblInformacaoAlmoxarifado.Top + (6 * 333)
        CmdConfirmarItem.Top = CmdConfirmarItem.Top + (6 * 365)
        CmdSairItem.Top = CmdSairItem.Top + (6 * 365)
    
    Else
    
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
        CmdConfirmarItem.Top = 1800
        CmdSairItem.Top = 1800
        PanCadItem.Height = PanCadItem.Height + (pCategoriaNivel * 400)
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
        lblInformacaoAlmoxarifado.Top = lblInformacaoAlmoxarifado.Top + (pCategoriaNivel * 250)
        CmdConfirmarItem.Top = CmdConfirmarItem.Top + (pCategoriaNivel * 300)
        CmdSairItem.Top = CmdSairItem.Top + (pCategoriaNivel * 300)
    End If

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

Private Sub CboMaterial_LostFocus()
    Dim XLO_MATERIAL As ADODB.Recordset
    
    If CboMaterial.Text <> "" Then
        Call CalculaSaldoMaterial
        
        'DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        XGT_SQL = "Select slma_vl_PontoReposicao from ConsGenMateriais where mate_cd_Reduzido = " & Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000") & _
                  "and mate_nr_Digito = " & DatMateriais.Recordset!mate_nr_Digito.Value
                  
        SubQOpenRecordset XLO_MATERIAL, XGT_SQL, Estatico
        If Not IsNull(XLO_MATERIAL!slma_vl_PontoReposicao) Then
            If (XLO_MATERIAL!slma_vl_PontoReposicao) <> 0 Then
                If (Val(LblSaldoTotal) < XLO_MATERIAL!slma_vl_PontoReposicao) Or (Val(LblSaldoTotal) = XLO_MATERIAL!slma_vl_PontoReposicao) Then
                    MsgBox "O ponto de reposição do material " & DatMateriais.Recordset!mate_tx_NomeBase & " foi atingido. Uma nova solicitação de compra deverá ser realizada.", vbCritical + vbOKOnly, "ATENÇÃO"
                End If
            End If
            XLO_MATERIAL.Close
            Set XLO_MATERIAL = Nothing
        End If
    End If
End Sub

Private Sub cboEmpreendimento_LostFocus()
    If (cboEmpreendimento.SelectedItem > 0) Then
        Dim XLO_ORCAMENTO As New ADODB.Recordset
        
        DatEmpreendimento.Recordset.Bookmark = cboEmpreendimento.SelectedItem
        mskCodEmpreendimento.PromptInclude = False
        mskCodEmpreendimento.Text = Format(DatEmpreendimento.Recordset!empd_cd_Empreendimento.Value, "0000")
        
        mskCodOrcamento.Enabled = True
        cboOrcamento.Enabled = True
        
        'Carrega o combo de orçamento por empresa e empreendimento
        XGT_SQL = "SELECT * FROM OrcamentosObras where empr_cd_Empresa = (" & _
                  PCodEmpresa & ") AND empd_cd_Empreendimento = (" & _
                  DatEmpreendimento.Recordset!empd_cd_Empreendimento.Value & ") ORDER BY orob_tx_Descricao"
                  
        SubQOpenRecordset XLO_ORCAMENTO, XGT_SQL, Estatico
                
        If Not XLO_ORCAMENTO.EOF Then
            subConectarControleDadosNV DatOrcamento, XGT_SQL, Estatico
            cboOrcamento.BoundText = ""
        Else
            MsgBox "Não existem Orçamentos cadastrados para o Empreendimento selecionado.", vbCritical + vbOKOnly, "ATENÇÃO"
            'Limpa campos Orcamento
            cboOrcamento.BoundText = ""
            mskCodOrcamento.PromptInclude = False
            mskCodOrcamento.Text = ""
            mskCodOrcamento.PromptInclude = True
            mskCodOrcamento.Enabled = False
            cboOrcamento.Enabled = False
        End If
    Else
        'Limpa campos Orcamento
        cboOrcamento.BoundText = ""
        mskCodOrcamento.PromptInclude = False
        mskCodOrcamento.Text = ""
        mskCodOrcamento.PromptInclude = True
        mskCodOrcamento.Enabled = False
        cboOrcamento.Enabled = False
        mskCodEmpreendimento.PromptInclude = False
        mskCodEmpreendimento.Text = ""
        mskCodEmpreendimento.PromptInclude = True
    End If
End Sub

Private Sub cboOrcamento_LostFocus()
    If (cboOrcamento.SelectedItem > 0) Then
        Dim XLO_ETAPAS As New ADODB.Recordset
    
        DatOrcamento.Recordset.Bookmark = cboOrcamento.SelectedItem
        mskCodOrcamento.PromptInclude = False
        mskCodOrcamento.Text = DatOrcamento.Recordset!orob_tx_Codigo.Value
        
        mskCodEtapa.Enabled = True
        cboEtapa.Enabled = True
        
        'Carrega o combo de etapa por orçamento
        XGT_SQL = "SELECT * FROM Etapas where orob_id_OrcamentoObra = (" & _
                  DatOrcamento.Recordset!orob_id_OrcamentoObra.Value & ") ORDER BY etap_tx_Descricao"
                    
        SubQOpenRecordset XLO_ETAPAS, XGT_SQL, Estatico
                
        If Not XLO_ETAPAS.EOF Then
            subConectarControleDadosNV DatEtapa, XGT_SQL, Estatico
            cboEtapa.BoundText = ""
        Else
            MsgBox "Não existem Etapas cadastradas para o Orçamento selecionado.", vbCritical + vbOKOnly, "ATENÇÃO"
            'Limpa campos Etapa
            cboEtapa.BoundText = ""
            mskCodEtapa.PromptInclude = False
            mskCodEtapa.Text = ""
            mskCodEtapa.PromptInclude = True
            mskCodEtapa.Enabled = False
            cboEtapa.Enabled = False
        End If
                    
    Else
        'Limpa campos Etapa
        cboEtapa.BoundText = ""
        mskCodEtapa.PromptInclude = False
        mskCodEtapa.Text = ""
        mskCodEtapa.PromptInclude = True
        mskCodEtapa.Enabled = False
        cboEtapa.Enabled = False
        mskCodOrcamento.PromptInclude = False
        mskCodOrcamento.Text = ""
        mskCodOrcamento.PromptInclude = True
    End If
End Sub

Private Sub cboEtapa_LostFocus()
    If (cboEtapa.SelectedItem > 0) Then
        DatEtapa.Recordset.Bookmark = cboEtapa.SelectedItem
        mskCodEtapa.PromptInclude = False
        mskCodEtapa.Text = DatEtapa.Recordset!etap_tx_Codigo.Value
    Else
        'Limpa campos Etapa
        mskCodEtapa.PromptInclude = False
        mskCodEtapa.Text = ""
        mskCodEtapa.PromptInclude = True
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
    Dim XLO_CONSITSA As ADODB.Recordset
    Dim XLO_CONSIGNA As ADODB.Recordset
    
    If VFX_ITENS(0, 0) <> Empty Then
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

        'Preenchendo mskCodMaterial com o código reduzido do material selecionado
        mskCodMaterial.Text = Format(DatMateriais.Recordset!mate_cd_Reduzido.Value, "00000") & _
        "-" & DatMateriais.Recordset!mate_nr_Digito.Value

        mskCodMaterial.Enabled = False
        LblCodMaterial.Enabled = False
        cmdLimpaMaterial.Enabled = False
        
        
        'Verifica se a empresa utiliza o módulo OrcamentoObra
        If PControleOrcamentoObra Then
        
            'Preenchendo campos do Empreendimento
            XGT_SQL = "SELECT * FROM Empreendimentos WHERE empd_cd_Empreendimento =" & _
                        TDBGrid1.Columns("CodEmpreendimento").Value & " ORDER BY empd_tx_Nome"
            subConectarControleDadosNV DatEmpreendimento, XGT_SQL, Estatico
                        
            cboEmpreendimento.Text = ""
            cboEmpreendimento.BoundText = TDBGrid1.Columns("CodEmpreendimento").Value
            cboEmpreendimento.Enabled = False
    
            mskCodEmpreendimento.Text = DatEmpreendimento.Recordset!empd_cd_Empreendimento.Value
    
            mskCodEmpreendimento.Enabled = False
            lblEmpreendimento.Enabled = False
            cmdLimpaEmpreendimento.Enabled = False
            
            'Preenchendo campos do OrcamentosObras
            XGT_SQL = "SELECT * FROM OrcamentosObras where orob_id_OrcamentoObra = (" & _
                        TDBGrid1.Columns("CodOrcamento").Value & ") ORDER BY orob_tx_Descricao"

            subConectarControleDadosNV DatOrcamento, XGT_SQL, Estatico
                        
            cboOrcamento.Text = ""
            cboOrcamento.BoundText = TDBGrid1.Columns("CodOrcamento").Value
            cboOrcamento.Enabled = False
    
            mskCodOrcamento.PromptInclude = False
            mskCodOrcamento.Text = DatOrcamento.Recordset!orob_tx_Codigo.Value
    
            mskCodOrcamento.Enabled = False
            lblOrcamento.Enabled = False
            cmdLimpaOrcamento.Enabled = False
            
            'Preenchendo campos da Etapa
            XGT_SQL = "SELECT * FROM Etapas where etap_id_Etapa = (" & _
                        TDBGrid1.Columns("CodEtapa").Value & ") ORDER BY etap_tx_Descricao"

            subConectarControleDadosNV DatEtapa, XGT_SQL, Estatico
                        
            cboEtapa.Text = ""
            cboEtapa.BoundText = TDBGrid1.Columns("CodEtapa").Value
            cboEtapa.Enabled = False
    
            mskCodEtapa.PromptInclude = False
            mskCodEtapa.Text = DatEtapa.Recordset!etap_tx_Codigo.Value
    
            mskCodEtapa.Enabled = False
            lblEtapa.Enabled = False
            cmdLimpaEtapa.Enabled = False
        
        End If
        

        
        CboUnidadeFornecimento.BoundText = TDBGrid1.Columns("Un. Forn").Value
        For XGI_INDICE = 0 To LblCategoria.UBound - 1
            LblCategoria(XGI_INDICE).Enabled = False
        Next
        
        'Preenchendo LblSaldoTotal com o saldo do material selecionado
        LblSaldoTotal.Caption = FunValMenorSaldo( _
                                    XFT_CODALMOXARIFADO, _
                                    DatMateriais.Recordset!mate_cd_Reduzido.Value, _
                                    4, _
                                    DtpDTMovimento.Value, _
                                    XFF_MENORNORMAL, _
                                    XFF_MENORDOADO, _
                                    XFF_MENORCONSIGNADO)

        LblValorUnitario.Caption = CDbl(TDBGrid1.Columns("Vl Unit.").Value)
        TxtVlQuantidade.Text = CDbl(TDBGrid1.Columns("Qtd.").Value)
        TxtVlQuantidade.Text = FunFormtCasaDesc(TxtVlQuantidade.Text, 0)
        
        'Preenchendo  CboUnidadeFornecimento com a(s) unidade(s) de fornecimento do material selecionado
        XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
                  "WHERE mate_cd_reduzido = " & DatMateriais.Recordset.Fields("mate_cd_reduzido").Value
        subConectarControleDadosNV DatUnidadeFornecimento, XGT_SQL, Estatico
        DatUnidadeFornecimento.Recordset.Find "unfo_bl_UnidadePadrao='S'"
        CboUnidadeFornecimento.BoundText = DatUnidadeFornecimento.Recordset!unfo_cd_UnidadeFornecimento
        Call CboUnidadeFornecimento_Change
      
        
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
    
    'Campos controlados apenas quando a empresa utiliza o módulo OrcamentoObra
    If PControleOrcamentoObra Then
    
        mskCodEmpreendimento.PromptInclude = False
        If Len(Trim((mskCodEmpreendimento.Text))) = 0 Then
            MsgBox "O Empreendimento é Obrigatório", vbCritical, "ATENÇÃO"
            mskCodEmpreendimento.PromptInclude = True
            mskCodEmpreendimento.SetFocus
            Exit Sub
        End If
        mskCodEmpreendimento.PromptInclude = True
        
        mskCodOrcamento.PromptInclude = False
        If Len(Trim((mskCodOrcamento.Text))) = 0 Then
            MsgBox "O Orçamento é Obrigatório", vbCritical, "ATENÇÃO"
            mskCodOrcamento.PromptInclude = True
            mskCodOrcamento.SetFocus
            Exit Sub
        End If
        mskCodOrcamento.PromptInclude = True
        
        mskCodEtapa.PromptInclude = False
        If Len(Trim((mskCodEtapa.Text))) = 0 Then
            MsgBox "A Etapa é Obrigatória", vbCritical, "ATENÇÃO"
            mskCodEtapa.PromptInclude = True
            mskCodEtapa.SetFocus
            Exit Sub
        End If
        mskCodEtapa.PromptInclude = True
        
        XFI_IDEMPREENDIMENTO = DatEmpreendimento.Recordset!empd_cd_Empreendimento.Value
        XFI_IDORCAMENTO = DatOrcamento.Recordset!orob_id_OrcamentoObra.Value
        XFI_IDETAPA = DatEtapa.Recordset!etap_id_Etapa.Value

    End If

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
    If CDbl(TxtVlQuantidade.Text) > CDbl(Trim(LblSaldoTotal.Caption)) Then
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
    
    XLF_QUANTIDADE = CDbl(TxtVlQuantidade.Text)
    If XLF_QUANTIDADE > XFF_MENORNORMAL Then
        XLF_QTDNORMAL = XFF_MENORNORMAL
    Else
        XLF_QTDNORMAL = XLF_QUANTIDADE
    End If
    XLF_QUANTIDADE = XLF_QUANTIDADE - XLF_QTDNORMAL
    
    If XLF_QUANTIDADE > XFF_MENORDOADO Then
        If XFF_MENORDOADO < 0 Then  'Ocorreram casos na APAE onde o saldo do material estava = -1
            XLF_QTDDOADO = 0
        Else
            XLF_QTDDOADO = XFF_MENORDOADO
        End If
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
    If PControleOrcamentoObra Then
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
            DtpDTMovimento.Value, _
            XLF_QTDNORMAL, _
            XLF_QTDDOADO, _
            XLF_QTDCONSIGNADO, _
            XFI_IDEMPREENDIMENTO, _
            XFI_IDORCAMENTO, _
            XFI_IDETAPA), _
            VFX_ITENS, TDBGrid1
    Else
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
            DtpDTMovimento.Value, _
            XLF_QTDNORMAL, _
            XLF_QTDDOADO, _
            XLF_QTDCONSIGNADO, _
            funNull(XFI_IDEMPREENDIMENTO), _
            funNull(XFI_IDORCAMENTO), _
            funNull(XFI_IDETAPA)), _
            VFX_ITENS, TDBGrid1
    End If
    ElseIf XFT_ITENSMATERIAIS = "A" Then
        TDBGrid1.Columns(2) = CboUnidadeFornecimento.BoundText
        TDBGrid1.Columns(3) = CDbl(TxtVlQuantidade.Text)
        TDBGrid1.Columns(4) = CDbl(LblValorUnitario.Caption)
        TDBGrid1.Columns(7) = XFT_ITENSMATERIAIS
        TDBGrid1.Columns(11) = XLF_QTDNORMAL
        TDBGrid1.Columns(12) = XLF_QTDDOADO
        TDBGrid1.Columns(13) = XLF_QTDCONSIGNADO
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

Private Sub CmdEntrega_Click()
    If IsDate(TDBGrid1.Columns("Data Entrega").Value) Then
        TDBGrid1.Columns("Data Entrega").Value = ""
    Else
        TDBGrid1.Columns("Data Entrega").Value = Format(Date, "dd/mm/yy")
    End If
    TDBGrid1.Columns("Situacao") = "A"
    TDBGrid1.Update
End Sub

Private Sub CmdExcluir_Click()
    'On Error GoTo ErroExcluir
    Dim XLO_CONSITSA As ADODB.Recordset
    Dim XLO_CONSIGNA As ADODB.Recordset
    Dim XLF_QUANTIDADE As Double
    Dim XLF_QTDNORMAL       As Double
    Dim XLF_QTDDOADO        As Double
    Dim XLF_QTDCONSIGNADO   As Double
    
    If VFX_ITENS(0, 0) <> Empty Then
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
            'CHECA SALDO PARA POSSIBILITAR RECUPERAÇÃO DO CONSUMO
'            XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, 11)
'            XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, 12)
'            XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, 13)
'            If funChecaSaldo("S", _
'                             DtpDTMovimento.Value, _
'                             DtpDTMovimento.Value, _
'                             XFT_CODALMOXARIFADO, _
'                             CLng(Chave), _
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
    Dim XLO_ALMOXARIFADO As ADODB.Recordset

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
        'XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
            XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'" & _
                      " ORDER BY mate_tx_NomeGenerico"
    Else
'        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido not in (" & _
'                  XLT_LISTAMAT & ") ORDER BY mate_tx_NomeGenerico"
        XGT_SQL = "SELECT * FROM ConsEstMateriasCombo WHERE mate_cd_Reduzido not in (" & _
                  XLT_LISTAMAT & ") AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'" & _
                  " ORDER BY mate_tx_NomeGenerico"
    End If
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    CboMaterial.BoundText = ""
    CboMaterial.Enabled = True
    mskCodMaterial.Enabled = True
    LblCodMaterial.Enabled = True
    For XGI_INDICE = 0 To LblCategoria.UBound - 1
        LblCategoria(XGI_INDICE).Enabled = True
    Next
    
    'Exibe o almoxarifado em que os materiais possuem saldo
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
              
    SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Estatico
    If Not XLO_ALMOXARIFADO.EOF Then
        lblInformacaoAlmoxarifado.Caption = "*Materiais com saldo no almoxarifado: " & _
            XLO_ALMOXARIFADO!cere_tx_Descricao.Value
    End If
    XLO_ALMOXARIFADO.Close
'=======================================================================================================================
'SALDOS
    CboUnidadeFornecimento.BoundText = ""
    fraDevolucao.Enabled = False
    CmdGravar.Enabled = False
    CmdRetornar.Enabled = False
    mskCodMaterial.SetFocus
'=======================================================================================================================
'EMPREENDIMENTOS - combo
    XGT_SQL = "SELECT * FROM ConsCAPEmpreendimentos where empr_cd_Empresa = (" & _
                  PCodEmpresa & ") ORDER BY empd_tx_Nome"
    subConectarControleDadosNV DatEmpreendimento, XGT_SQL, Estatico
    
    cboEmpreendimento.Enabled = True
    mskCodEmpreendimento.Enabled = True
    cboOrcamento.Enabled = True
    mskCodOrcamento.Enabled = True
    cboEtapa.Enabled = True
    mskCodEtapa.Enabled = True

End Sub

Private Sub CmdLimpaCrDestino_Click()
    CboCrDestino.BoundText = ""
    
End Sub

Private Sub CmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
    mskCodMaterial.PromptInclude = False
    mskCodMaterial.Text = ""
    mskCodMaterial.PromptInclude = True
End Sub

Private Sub cmdLimpaEmpreendimento_Click()
    cboEmpreendimento.BoundText = ""
    mskCodEmpreendimento.PromptInclude = False
    mskCodEmpreendimento.Text = ""
    mskCodEmpreendimento.PromptInclude = True
End Sub

Private Sub cmdLimpaOrcamento_Click()
    cboOrcamento.BoundText = ""
    mskCodOrcamento.PromptInclude = False
    mskCodOrcamento.Text = ""
    mskCodOrcamento.PromptInclude = True
End Sub

Private Sub cmdLimpaEtapa_Click()
    cboEtapa.BoundText = ""
    mskCodEtapa.PromptInclude = False
    mskCodEtapa.Text = ""
    mskCodEtapa.PromptInclude = True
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
'CHECA SALDO DO MATERIAL
    XFB_CHECASALDO = True
    If TDBGrid1.Columns(0) = "" Then
        Exit Sub
    End If
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        If VFX_ITENS(XGI_INDICE, 7) <> "E" Then
            '===================================================================================================
            XLF_QTDNORMAL = VFX_ITENS(XGI_INDICE, 11)
            XLF_QTDDOADO = VFX_ITENS(XGI_INDICE, 12)
            XLF_QTDCONSIGNADO = VFX_ITENS(XGI_INDICE, 13)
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
            '===================================================================================================
        End If
    Next
End Sub


'Carregando Formulario
Private Sub Form_Load()
'VARIAVEIS
    Dim XLO_SAIDA As ADODB.Recordset
    
    Set Formulario = FrmSaidaMaterial

'SELECIONA DADOS DO ALMOXARIFADOS ORIGEM
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_empresa=" & PCodEmpresa & _
              " AND cere_cd_Pcr='" & XFT_CODALMOXARIFADO & "'"
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    LblCodCrOrigem.Caption = XLO_SAIDA!cere_cd_estruturado.Value
    LblCodCrOrigem.Enabled = False
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
'SELECIONA CENTRO DE CUSTOS DESTINO
    XGT_SQL = "SELECT * FROM CentroResultados WHERE " & _
              "empr_cd_empresa=" & PCodEmpresa & " AND cere_tx_tipo = 'A' AND cere_tx_status = 'A' ORDER BY cere_tx_Descricao"
    subConectarControleDadosNV DatCrDestino, XGT_SQL, Estatico

'TITULO
    FrmSaidaMaterial.Caption = "Cadastro de Consumo"
    LblDtSaida.Caption = LblDtSaida.Caption & " do Consumo:"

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
    
    XFL_CODSAIDA = Chave
    If XInserir = "I" Then
        Me.Caption = Me.Caption & " - Inclusão"
        subPrepararInsercao
    ElseIf XInserir = "A" Then
        Me.Caption = Me.Caption & " - Alteração"
        subPreencheCampos
    ElseIf XInserir = "B" Then
        Me.Caption = Me.Caption & " - Entrega de Materiais"
        TDBGrid1.Columns("Data Entrega").Visible = True
        CmdEntrega.Visible = True
        subPreencheCampos
    End If
    
End Sub
' Prepara para inclusão
Sub subPrepararInsercao()
    Dim XLL_TOP As Long
'Ajusta painel principal
    XLL_TOP = 300
    LblCrDestino.Top = XLL_TOP
    MskCrDestino.Top = XLL_TOP
    CboCrDestino.Top = XLL_TOP
    CmdLimpaCrDestino.Top = XLL_TOP
    XLL_TOP = 800
    LblRequisicao.Top = XLL_TOP
    TxtNRequisicao.Top = XLL_TOP
    LblDtSaida.Top = XLL_TOP
    DtpDTMovimento.Top = XLL_TOP
    LblVlTotal.Top = XLL_TOP
    LblValorTotal.Top = XLL_TOP
    
    LblNumDoc.Caption = ""
    LblNumDoc.Visible = False
    LblNDocumento.Visible = False
    CboCrDestino.BoundText = ""
    MskCrDestino.Mask = ""
    MskCrDestino.Text = ""
    MskCrDestino.Mask = pPCRmascara
    TxtNRequisicao.Text = ""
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
    Dim XLO_SAIDA   As ADODB.Recordset
    Dim XLO_ITENS   As ADODB.Recordset
    Dim XLO_PESQUISA   As ADODB.Recordset
       
    
'INICIA VETOR E GRID
    VFX_ITENS.ReDim 0, 0, 0, TDBGrid1.Columns.Count - 1
    VFX_ITENS.Clear
    Set TDBGrid1.Array = VFX_ITENS
    TDBGrid1.ReBind
    TDBGrid1.Enabled = True
    
'SELECIONA A SAIDA
    XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem =" & Chave
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        LblNumDoc.Caption = XLO_SAIDA!sama_nr_NotaFiscal.Value
        CboCrDestino.BoundText = XLO_SAIDA!cere_cd_PcrDestino.Value
        MskCrDestino.Enabled = False
        CboCrDestino.Enabled = False
        CmdLimpaCrDestino.Enabled = False
        TxtNRequisicao.Text = FunNulo(XLO_SAIDA!sama_nr_Requisicao.Value)
        TxtNRequisicao.Enabled = False
        DtpDTMovimento.Value = FunNulo(XLO_SAIDA!sama_dt_Saida.Value)
'        DtpDTMovimento.Enabled = False
        LblValorTotal.Caption = FunNuloVal(XLO_SAIDA!sama_vl_TotalSaida.Value)
        LblValorTotal.Caption = FunFormtCasaDesc(LblValorTotal.Caption, 0)
        'ITENS
        XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & Chave & _
                  " ORDER BY sama_nr_Ordem, mate_cd_Reduzido, itsa_cd_Codigo"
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
                    CDbl(FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value))
                VFX_ITENS(XGI_INDICE, 4) = FunNuloVal(XLO_ITENS!itsa_vl_Unitario.Value)
                VFX_ITENS(XGI_INDICE, 5) = FunNulo(XLO_ITENS!mate_cd_Estoque.Value)
                VFX_ITENS(XGI_INDICE, 6) = FunNulo(XLO_ITENS!mate_cd_Reduzido.Value)
                VFX_ITENS(XGI_INDICE, 7) = ""
                VFX_ITENS(XGI_INDICE, 8) = FunNuloVal(XLO_ITENS!itsa_cd_Codigo.Value)
                VFX_ITENS(XGI_INDICE, 9) = FunNuloVal(XLO_ITENS!cate_cd_categoria.Value)
                VFX_ITENS(XGI_INDICE, 10) = FunNulo(XLO_ITENS!ITSA_DT_ENTREGA.Value)
                Select Case FunNulo(XLO_ITENS!itsa_cd_NaturezaItem.Value)
                    Case "N"
                        VFX_ITENS(XGI_INDICE, 11) = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                    Case "D"
                        VFX_ITENS(XGI_INDICE, 12) = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                    Case "C"
                        VFX_ITENS(XGI_INDICE, 13) = FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)
                End Select
                
                'Preenche os campos caso a empresa utilize o módulo OrçamentoObra
                If PControleOrcamentoObra Then
                     VFX_ITENS(XGI_INDICE, 14) = FunNuloVal(XLO_ITENS!empd_cd_Empreendimento.Value)
                     VFX_ITENS(XGI_INDICE, 15) = FunNuloVal(XLO_ITENS!orob_id_OrcamentoObra.Value)
                     VFX_ITENS(XGI_INDICE, 16) = FunNuloVal(XLO_ITENS!etap_id_Etapa.Value)
                End If
                
                XLO_ITENS.MoveNext
            Loop
            TDBGrid1.ReBind
        End If
        XLO_ITENS.Close
        Set XLO_ITENS = Nothing
    End If
    If XLO_SAIDA!sama_tx_AplicacaoDireta.Value <> "N" Then
        CmdInserir.Enabled = False
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdGravar.Enabled = False
        MsgBox "Esta Saída trata-se de uma Aplicação Direta, " & _
        "Não é Possivel efetuar alterações nela", vbCritical + vbApplicationModal + vbOKOnly, _
        "ATENÇÃO"
    End If
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    Screen.MousePointer = vbDefault
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
'TRATAMENTO DE ERRO
    On Error GoTo TrataErro

'VARIAVEIS
    Dim XLO_SAIDA               As ADODB.Recordset  'QUERY QUE ARMAZENA A SAIDA
    Dim XLO_ITSAIDA             As ADODB.Recordset  'QUERY QUE ARMAZENA OS ITENS DE SAIDA
    Dim XLI_INDNATU             As Integer          'ARMAZENA INDICE DE PESQUISA DA NATUREZA
    Dim XLT_NATITEM             As String           'ARMAZENA A NATURAZA DO ITEM
    Dim XLL_CODITEM             As Long
    Dim XLO_CONSITSA            As ADODB.Recordset
    Dim VLX_ITENS               As New XArray
    Dim XLO_CONSIGNACAO         As ADODB.Recordset
    Dim XLF_SAIDA               As Double
    Dim VLX_LTCONSIGNACAO       As New XArrayDB
    Dim XLI_INDICE              As Integer
    Dim XLI_NCONSG              As Integer
    Dim XLF_SLCONSIGNADO        As Double
    Dim XLF_NOVASAIDA           As Double
    Dim XLB_ENTREGOURM          As Boolean          'Controlar se todos os materiais da RM foram entregues
    Dim XLF_QTDTOTAL            As Double   'Quantidade total do material
    Dim XLF_QTDNATUREZA         As Double   'Quantidade do material para a natureza do item
    Dim XLF_SALDO               As Double   'Saldo do item para determinada natureza
    Dim XLF_QUANTIDADE          As Double
    Dim XLF_INDEXADOR           As Double
    Dim valorXLF_NOVASAIDA      As String

    
    'Dim XLO_ENTRADA         As ADODB.Recordset
    'Dim XLO_ITENTRADA       As ADODB.Recordset

'CHECAGEM DAS INFORMAÇÕES
    If TxtNRequisicao.Text = "" Then
        TxtNRequisicao.Text = CStr(FunChecarNumRM())
    End If
    If funChecarCampos Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    Conexao.BeginTrans

'GRAVA A SAIDA DO MATERIAL
    If XInserir = "I" Then
    'INCLUSAO
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem= -1"
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
        XLO_SAIDA.AddNew
'DADOS DA NOTA
        XLO_SAIDA!cere_cd_PcrOrigem.Value = XFT_CODALMOXARIFADO
        XLO_SAIDA!cere_cd_PcrDestino.Value = DatCrDestino.Recordset!cere_cd_Pcr.Value
        XLO_SAIDA!sama_nr_Requisicao.Value = FunNulo(TxtNRequisicao.Text)
        XLO_SAIDA!sama_tx_AplicacaoDireta.Value = "N"
        XLO_SAIDA!sama_cd_NaturezaDocumento.Value = "4" 'XGT_ESTOQUESAIDA
    Else
    'ALTERAÇÃO
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Ordem = " & XFL_CODSAIDA
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Dinamico
    End If
'VALORES
    XLO_SAIDA!sama_dt_Saida.Value = DtpDTMovimento.Value
    XLO_SAIDA!sama_vl_TotalSaida.Value = CDbl(FunNuloVal(LblValorTotal.Caption))
    XLO_SAIDA!func_cd_operador.Value = func_cd_operador
    
'VALORES PARA CONTROLE DO MÓDULO ORCAMENTO OBRA
    If PControleOrcamentoObra Then
        XLO_SAIDA!empd_cd_Empreendimento.Value = XFI_IDEMPREENDIMENTO
        XLO_SAIDA!orob_id_OrcamentoObra.Value = XFI_IDORCAMENTO
        XLO_SAIDA!etap_id_Etapa.Value = XFI_IDETAPA
    End If
    XLO_SAIDA.Update

'SELECIONA O NUMERO DA SAIDA PARA ARMAZENA NO NUMERO DA NOTA FISCAL
    XFL_CODSAIDA = XLO_SAIDA!sama_nr_Ordem.Value
    Chave = XFL_CODSAIDA
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
    
    LblNumDoc.Caption = Format(XFL_CODSAIDA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
    XGT_SQL = "UPDATE SaidaMateriais SET sama_nr_NotaFiscal = '" & _
              LblNumDoc.Caption & "' WHERE sama_nr_Ordem= " & XFL_CODSAIDA
    Conexao.Execute XGT_SQL

'GRAVA ITENS
    XLB_ENTREGOURM = True
'    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
'              XFL_CODSAIDA
'    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Dinamico
    'SELEÇÃO DOS ITEMS
    For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
        XLF_QTDTOTAL = VFX_ITENS(XGI_INDICE, 3)
        For XLI_INDNATU = 0 To 2
            'SELEÇÃO DA NATUREZA DO ITEM
            XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & _
                      XFL_CODSAIDA
            Select Case XLI_INDNATU
                Case 0
                    XGT_SQL = XGT_SQL & " AND mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='N'"
                    'XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "N"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 11)
                Case 1
                    XGT_SQL = XGT_SQL & " AND mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='D'"
                    'XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "D"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 12)
                Case 2
                    XGT_SQL = XGT_SQL & " AND mate_cd_Reduzido=" & VFX_ITENS(XGI_INDICE, 6) & _
                              " AND itsa_cd_NaturezaItem='C'"
                    'XLO_ITSAIDA.Filter = XGT_SQL
                    XLT_NATITEM = "C"
                    XLF_QTDNATUREZA = VFX_ITENS(XGI_INDICE, 13)
            End Select
            SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Dinamico
            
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
                    XLO_ITSAIDA!itsa_vl_QuantSaida.Value = XLF_QTDNATUREZA
                    XLO_ITSAIDA!itsa_vl_Unitario.Value = CDbl(VFX_ITENS(XGI_INDICE, 4))
                    
                    XLF_INDEXADOR = FunCotacaoMoedaPadrao(CStr(Format(Me.DtpDTMovimento.Value, "mm/dd/yyyy")), True)
                    
                    XLO_ITSAIDA!itsa_vl_CustoIndexador.Value = CDbl(VFX_ITENS(XGI_INDICE, 4)) / XLF_INDEXADOR
                    XLO_ITSAIDA!itsa_dt_Movimento.Value = DtpDTMovimento.Value
                    'Gravação da data de entrega do material (para RMs)
                    If IsDate(VFX_ITENS(XGI_INDICE, 10)) Then
                        XLO_ITSAIDA!ITSA_DT_ENTREGA.Value = CVDate(VFX_ITENS(XGI_INDICE, 10))
                    Else
                        XLO_ITSAIDA!ITSA_DT_ENTREGA.Value = Null
                        XLB_ENTREGOURM = False
                    End If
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
                                ' Linha alterada em 20/05/08 - Patrícia. Foi adicionada a função funTransfVirgPontoVariant ao valor XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                                XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                                "cons_vl_QuantSaida - " & funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value) & _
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
                            ' Linha alterada em 20/05/08 - Patrícia. Foi adicionada a função funTransfVirgPontoVariant ao valor XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                            XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = " & _
                            "cons_vl_QuantSaida - " & funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value) & _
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
'        'Se QTD_TOTAL > 0 significa que o saldo total não foi suficiente,
'        'deve então dar uma mensagem e sair sem gravar
'        If XLF_QTDTOTAL > 0 Then
'            MsgBox "O Material abaixo não possui saldo suficiente para este consumo." & _
'            Chr(10) & "Código...: " & VFX_ITENS(XGI_INDICE, 0) & _
'            Chr(10) & "Descrição: " & VFX_ITENS(XGI_INDICE, 1) & "" _
'            , vbCritical, "ATENÇÃO"
'            Conexao.RollbackTrans
'            Exit Sub
'        End If
    Next
    XLO_ITSAIDA.Close

'GRAVA CONTABILIZAÇÃO DA NOTA
    Call subContabilizaSaida(VFX_ITENS, XFL_CODSAIDA, DatCrDestino.Recordset!cere_cd_Pcr, CboCrDestino.Text, "RM" & TxtNRequisicao.Text, DtpDTMovimento.Value, "SAIDA")
    
'ATUALIZA A TABELA DE SaidaMateriais IDENTIFICANDO SE TODA A RM JÁ FOI ENTREGUE
    If XLB_ENTREGOURM Then
        XGT_SQL = "UPDATE SaidaMateriais SET sama_tx_Entregue = 'S'" & _
                  "   WHERE sama_nr_Ordem= " & XFL_CODSAIDA
        Conexao.Execute XGT_SQL
    Else
        XGT_SQL = "UPDATE SaidaMateriais SET sama_tx_Entregue = 'N'" & _
                  "   WHERE sama_nr_Ordem= " & XFL_CODSAIDA
        Conexao.Execute XGT_SQL
    End If

'ARMAZENA OS ITENS NA ARRAY, CASO SEJA EFETUADO O CALCULO RETROATIVO
    XGT_SQL = "SELECT * FROM ItensSaida WHERE sama_nr_Ordem = " & XFL_CODSAIDA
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
                    VLX_LTCONSIGNACAO(XLI_INDICE, 2) = XLO_CONSIGNACAO!focl_cd_FornCli.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 3) = XLO_CONSIGNACAO!iten_cd_Codigo.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 4) = XLO_CONSIGNACAO!enma_nr_Ordem.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 5) = XLO_CONSIGNACAO!cons_vl_QuantEntrada.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 6) = XLO_CONSIGNACAO!cons_vl_QuantSaida.Value
                    VLX_LTCONSIGNACAO(XLI_INDICE, 7) = XLO_CONSIGNACAO!cons_vl_QuantEntrada.Value - _
                            XLO_CONSIGNACAO!cons_vl_QuantSaida.Value
                    XLO_CONSIGNACAO.MoveNext
                Loop
                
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
                            ' Linha alterada em 20/05/08 - Patrícia. Foi adicionada a função funTransfVirgPontoVariant ao valor XLO_CONSITSA!cons_vl_QuantUtilizada.Value
                            VLX_LTCONSIGNACAO(XLI_INDICE, 6) = VLX_LTCONSIGNACAO(XLI_INDICE, 6) - _
                                funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value)
                            VLX_LTCONSIGNACAO(XLI_INDICE, 7) = VLX_LTCONSIGNACAO(XLI_INDICE, 7) + _
                                funTransfVirgPontoVariant(XLO_CONSITSA!cons_vl_QuantUtilizada.Value)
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
                        
                        valorXLF_NOVASAIDA = funTransfVirgPontoDouble(XLF_NOVASAIDA) 'Linha adicionada em 13/05/08 - Patrícia
                        'Linha alterada em 13/05/08 - Patrícia
                        XGT_SQL = "UPDATE Consignacoes SET cons_vl_QuantSaida = cons_vl_QuantSaida + " & _
                            valorXLF_NOVASAIDA & " WHERE mate_cd_Reduzido = " & _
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
                                  funTransfVirgPontoVariant(XLF_NOVASAIDA) & ")" ' Linha alterada em 20/05/08 - Patrícia. Esta linha substituiu a linha anterior (comentada abaixo), pois a função FunTrataFloat não faz a substituição da "," por ".".
                                  'FunTrataFloat (XLF_NOVASAIDA) & ")" ' Linha anterior
                        Conexao.Execute XGT_SQL
                    End If
                Next
            End If
            XLO_ITSAIDA.MoveNext
        Loop
    End If
    XLO_ITSAIDA.Close
    
    'Fechando a transação para liberar as tabelas de contabilidade e financeiro
    'Se houver erro na rotina de custo médio os valores deverão ser recalculados através
    'da alteração e regravação deste documento para que a rotina seja chamada novamente
    'para efetuar os cálculos
    '04/2006 - Não é possível deixar este código fora da transação. Risco de inconsistência nos saldos e custo médio
    'Conexao.CommitTrans
    'Conexao.BeginTrans
    'ATUALIZA SALDO DO MATERIAL E CUSTO MEDIO
    If XInserir = "I" Then
        If DtpDTMovimento.Value >= XFD_ULTIMASAIDA Then 'SE DATA DE ENTREGA IGUAL A ULTIMA DATA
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
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Screen.MousePointer = vbDefault
End Sub


Function funProvisiona() As Boolean
    Dim XLB_PROVISIONA As Boolean
    Dim XLT_MENS        As String
    
    XLB_PROVISIONA = True
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        If funMesFechado(DtpDTMovimento.Value) <> "A" Then
            XLT_MENS = "Não é possível efetivar consumo nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
            MsgBox XLT_MENS, vbCritical, "ATENÇÃO"
            XLB_PROVISIONA = False
        End If
    
    End If
    
    funProvisiona = XLB_PROVISIONA
End Function



'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmSaidaMaterial
    Formulario.Top = 1000
    Formulario.Left = 0
    If MskCrDestino.Enabled Then
        MskCrDestino.SetFocus
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
'VARIAVEIS
    Dim XLO_SALDO As ADODB.Recordset
    Dim XLF_SALDON As Double, XLF_SALDOD As Double, XLF_SALDOC As Double
    
    funChecarCampos = True

'CHECA CAMPOS OBRIGATORIOS
    If FunObrigatorioCBO(CboCrDestino, "O Centro de Custo Destino é Obrigatório") Then Exit Function
    If FunObrigatorioTXT(TxtNRequisicao, "O Nº da Requisição é Obrigatório") Then Exit Function
    If VFX_ITENS.UpperBound(1) = 0 Then
        If VFX_ITENS(0, 7) = "E" Or VFX_ITENS(0, 0) = Empty Then
            MsgBox "Deve existir pelo Menos um Item", vbInformation + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
    End If

'VERIFICA DATA DO MOVIMENTO
    If DtpDTMovimento.Value > Date Then
        MsgBox "A " & Left(LblDtSaida.Caption, Len(LblDtSaida.Caption) - 1) & _
        " Não pode ser Superior a data Corrente", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Function
    End If

'VERIFICA SE REQUISIÇÃO JÁ FOI CADASTRADO
    If XInserir = "I" Then
        Dim XLO_REQUISICAO As ADODB.Recordset
        XGT_SQL = "SELECT * FROM ConsESTSaidaMaterial " & _
                    "WHERE empr_cd_empresa=" & PCodEmpresa & " AND " & _
                          "sama_nr_Requisicao='" & TxtNRequisicao.Text & "'"
        SubQOpenRecordset XLO_REQUISICAO, XGT_SQL, Estatico
        If Not XLO_REQUISICAO.EOF Then
            MsgBox "Nº de Requisição já Cadastra", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
            XLO_REQUISICAO.Close
            Exit Function
        End If
        XLO_REQUISICAO.Close
    End If

'verifica se existe cotação do indexador para a data
    If Not FunCotacao(CStr(DtpDTMovimento.Value)) Then Exit Function

'CHECA SALDO DO MATERIAL
    ' Retirei a chamada desta função porque o saldo já está sendo checado na inclusão, alteração ou exclusão do material
    'Call DtpDTMovimento_Change
    'If Not XFB_CHECASALDO Then
    '    Exit Function
    'End If

'CHECA SE POSSUI TODOS OS DADOS PARA EFETIVAR O LANÇAMENTO NA CONTABILIDADE
    If XGT_TIPOEXPORTACAO = "PC" Then   'Base Provisão e Caixa
        If Not funProvisiona() Then
            Exit Function
        End If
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
            Call CalculaSaldoMaterial
            If CboMaterial.Text = "" Then
                MsgBox "Não existe Material com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            End If
        Else
            MsgBox "Digito do Material esta Incorreto", vbInformation + vbOKOnly, "ATENÇÃO"
        End If
    End If
    mskCodMaterial.PromptInclude = True
End Sub

Private Sub mskCodEmpreendimento_GotFocus()
    subSelecionaMSK mskCodEmpreendimento
End Sub

Private Sub mskCodEmpreendimento_LostFocus()
    mskCodEmpreendimento.PromptInclude = False
    If Len(Trim(mskCodEmpreendimento.Text)) <> 0 Then
        mskCodEmpreendimento.Text = Format(mskCodEmpreendimento.Text, "0000")
        mskCodEmpreendimento.PromptInclude = True
                
        cboEmpreendimento.BoundText = mskCodEmpreendimento.Text
        If cboEmpreendimento.Text = "" Then
            MsgBox "Não existe Empreendimento com o código informado.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    mskCodEmpreendimento.PromptInclude = True
End Sub

Private Sub mskCodOrcamento_GotFocus()
    subSelecionaMSK mskCodOrcamento
End Sub

Private Sub mskCodOrcamento_LostFocus()
    mskCodOrcamento.PromptInclude = False
    If Len(Trim(mskCodOrcamento.Text)) <> 0 Then
        mskCodOrcamento.PromptInclude = True
                
        cboOrcamento.BoundText = mskCodOrcamento.Text
        If cboOrcamento.Text = "" Then
            MsgBox "Não existe Orçamento com o código informado.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    mskCodOrcamento.PromptInclude = True
End Sub

Private Sub mskCodEtapa_GotFocus()
    subSelecionaMSK mskCodEtapa
End Sub

Private Sub mskCodEtapa_LostFocus()
    mskCodEtapa.PromptInclude = False
    If Len(Trim(mskCodEtapa.Text)) <> 0 Then
        mskCodEtapa.PromptInclude = True
                
        cboEtapa.BoundText = mskCodEtapa.Text
        If cboEtapa.Text = "" Then
            MsgBox "Não existe Etapa com o código informado.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    mskCodEtapa.PromptInclude = True
End Sub

Private Sub MskCrDestino_GotFocus()
    subSelecionaMSK MskCrDestino
End Sub

Private Sub MskCrDestino_LostFocus()
'    MskCrDestino.PromptInclude = False
'    If Len(Trim(MskCrDestino.Text)) <> 0 Then
'        MskCrDestino.Text = Format(MskCrDestino.Text, Replace(pPCRmascara, "9", "0"))
'        MskCrDestino.PromptInclude = True
''        If MskCrDestino.Text = LblCodCrOrigem.Caption Then
''            MsgBox "O almoxarifado Central não Pode ser Utilizado neste Caso", _
''            vbCritical + vbOKOnly, "ATENÇÃO"
''            MskCrDestino.SetFocus
''        Else
'            CboCrDestino.BoundText = MskCrDestino.Text
'            If CboCrDestino.Text = "" Then
'                MsgBox "Não existe item de Centro de Resultados com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
'                MskCrDestino.SetFocus
'            End If
''        End If
'    End If
'    MskCrDestino.PromptInclude = True



    MskCrDestino.PromptInclude = False
    If Len(Trim(MskCrDestino.Text)) <> 0 Then
        MskCrDestino.PromptInclude = True
        
        Dim XLO_EXISTE As Object
        XGT_SQL = "SELECT * FROM CentroResultados " & _
                   "WHERE cere_cd_estruturado ='" & MskCrDestino.Text & "' AND " & _
                         "empr_cd_empresa = " & PCodEmpresa
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        If Not XLO_EXISTE.EOF Then
            CboCrDestino.BoundText = XLO_EXISTE!cere_cd_Pcr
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
            XLF_SALDOTOTAL = CDbl(LblSaldoTotal.Caption)
            If CDbl(TxtVlQuantidade.Text) > CDbl(XLF_SALDOTOTAL) Then
                MsgBox "A Quantidade Solicita não pode ser Superior ao Saldo", vbCritical, "ATENÇÃO"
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
