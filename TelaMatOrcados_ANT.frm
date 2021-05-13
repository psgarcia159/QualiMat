VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form TelaMatOrcados 
   Caption         =   "Tabela de Materiais Orçados"
   ClientHeight    =   4545
   ClientLeft      =   135
   ClientTop       =   1320
   ClientWidth     =   8880
   Icon            =   "TelaMatOrcados.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8880
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanTipo 
      Height          =   2790
      Left            =   1155
      TabIndex        =   16
      Top             =   585
      Visible         =   0   'False
      Width           =   6960
      _Version        =   65536
      _ExtentX        =   12277
      _ExtentY        =   4921
      _StockProps     =   15
      Caption         =   " Cadastro de Material Orçado"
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
      Begin VB.TextBox TxtVlQuantidadeItem 
         Alignment       =   1  'Right Justify
         Height          =   330
         Left            =   1710
         TabIndex        =   5
         Text            =   "TxtVlQuantidadeItem"
         Top             =   1860
         Width           =   1575
      End
      Begin VB.TextBox TxtCusto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1710
         TabIndex        =   4
         Text            =   "TxtCusto"
         Top             =   1440
         Width           =   1575
      End
      Begin VB.TextBox TxtUnidade 
         Height          =   315
         Left            =   1710
         MaxLength       =   5
         TabIndex        =   6
         Top             =   2280
         Width           =   1560
      End
      Begin VB.CommandButton CmdConfirmar 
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
         Height          =   375
         Left            =   4725
         TabIndex        =   7
         Top             =   2190
         Width           =   975
      End
      Begin VB.CommandButton CmdCancelar 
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
         Height          =   375
         Left            =   5820
         TabIndex        =   8
         Top             =   2190
         Width           =   975
      End
      Begin MSDataListLib.DataCombo CboObras 
         Bindings        =   "TelaMatOrcados.frx":08CA
         Height          =   315
         Left            =   1725
         TabIndex        =   1
         Top             =   435
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "cere_tx_NumObra"
         BoundColumn     =   "cere_tx_NumObra"
         Text            =   "CboObras"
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
      Begin MSAdodcLib.Adodc DatObras 
         Height          =   375
         Left            =   3600
         Top             =   195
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
         Caption         =   "DatObras"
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
      Begin MSDataListLib.DataCombo CboMaterial 
         Bindings        =   "TelaMatOrcados.frx":08E1
         Height          =   330
         Left            =   2010
         TabIndex        =   3
         Top             =   945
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
         Left            =   1050
         TabIndex        =   2
         Top             =   960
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
         Left            =   6405
         TabIndex        =   22
         Top             =   945
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaMatOrcados.frx":08FC
         Picture         =   "TelaMatOrcados.frx":0D4E
      End
      Begin MSAdodcLib.Adodc DatMateriais 
         Height          =   375
         Left            =   3585
         Top             =   720
         Visible         =   0   'False
         Width           =   2535
         _ExtentX        =   4471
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
      Begin MSComCtl2.DTPicker DtpDtBase 
         Height          =   315
         Left            =   5550
         TabIndex        =   27
         Top             =   1440
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   49545217
         CurrentDate     =   37391
      End
      Begin VB.Label LblDtBase 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Data Base:"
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
         Left            =   4485
         TabIndex        =   28
         Top             =   1500
         Width           =   960
      End
      Begin VB.Label LblQuantidadeItem 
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
         Left            =   150
         TabIndex        =   25
         Top             =   1920
         Width           =   1485
      End
      Begin VB.Label LblCusto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Custo:"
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
         Left            =   390
         TabIndex        =   24
         Top             =   1485
         Width           =   1245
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
         Left            =   195
         TabIndex        =   23
         Top             =   990
         Width           =   765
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
         Height          =   255
         Left            =   435
         TabIndex        =   18
         Top             =   2310
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Número da Obra:"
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
         Left            =   150
         TabIndex        =   17
         Top             =   495
         Width           =   1515
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaMatOrcados.frx":0E60
      Height          =   315
      Left            =   2817
      TabIndex        =   20
      Top             =   3765
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cere_cd_estruturado"
      BoundColumn     =   "cere_tx_numobra"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   615
      Top             =   510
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
      Caption         =   "Adodc1"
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   360
      Left            =   60
      TabIndex        =   15
      Top             =   4140
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
      _ExtentY        =   635
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdImportar 
         Caption         =   "I&mportar"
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
         Left            =   3324
         TabIndex        =   26
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdSair 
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
         Left            =   7740
         TabIndex        =   14
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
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
         Left            =   6633
         TabIndex        =   13
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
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
         Left            =   5530
         TabIndex        =   12
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Botao_Fil 
         Caption         =   "Se&leções"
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
         Left            =   4427
         TabIndex        =   11
         Top             =   15
         Width           =   1020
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
         Left            =   2221
         TabIndex        =   10
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdInserir 
         BackColor       =   &H00000000&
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
         Left            =   15
         TabIndex        =   0
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdAlterar 
         BackColor       =   &H00000000&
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
         Left            =   1118
         TabIndex        =   9
         Top             =   15
         Width           =   1020
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaMatOrcados.frx":0E75
      Height          =   3690
      Left            =   45
      TabIndex        =   21
      Top             =   30
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Número da Obra"
      Columns(0).DataField=   "cere_tx_NumObra"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código do Estoque"
      Columns(1).DataField=   "CodEstoque"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   16
      Columns(2)._MaxComboItems=   5
      Columns(2).ValueItems(0)._DefaultItem=   0
      Columns(2).ValueItems(0).Value=   "A"
      Columns(2).ValueItems(0).Value.vt=   8
      Columns(2).ValueItems(0).DisplayValue=   "Analítico"
      Columns(2).ValueItems(0).DisplayValue.vt=   8
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "S"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue=   "Sintético"
      Columns(2).ValueItems(1).DisplayValue.vt=   8
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   2
      Columns(2).Caption=   "Material"
      Columns(2).DataField=   "mate_tx_NomeBase"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Custo"
      Columns(3).DataField=   "maor_vl_custo"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   80
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "S"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(4).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(4).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(4).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(4).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(4).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(4).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(4).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(4).ValueItems(0).DisplayValue.vt=   9
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "N"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(4).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(4).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(4).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(4).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(4).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(4).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(4).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(4).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(4).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(4).ValueItems(1).DisplayValue.vt=   9
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   2
      Columns(4).Caption=   "Data Base"
      Columns(4).DataField=   "maor_dt_base"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   80
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "S"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(5).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(5).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(5).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(5).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(5).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(5).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(5).ValueItems(0).DisplayValue.vt=   9
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "N"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(5).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(5).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(5).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(5).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(5).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(5).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(5).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(5).ValueItems(1).DisplayValue.vt=   9
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Quantidade Total"
      Columns(5).DataField=   "maor_vl_qtdetotal"
      Columns(5).NumberFormat=   "###,##0.###0"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Unidade"
      Columns(6).DataField=   "maor_tx_unidade"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Código do Material no Orçamento"
      Columns(7).DataField=   "mate_tx_CodOrcamento"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "CodMaterial"
      Columns(8).DataField=   "mate_cd_reduzido"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   9
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=9"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1614"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1535"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=528"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=2223"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2143"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=5398"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=5318"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=2196"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=2117"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=530"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(32)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=1984"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=1905"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4).AllowSizing=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=529"
      Splits(0)._ColumnProps(39)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(41)=   "Column(4)._MinWidth=92875760"
      Splits(0)._ColumnProps(42)=   "Column(5).Width=1984"
      Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=1905"
      Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(5).AllowSizing=0"
      Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=530"
      Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(50)=   "Column(6).Width=1508"
      Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=1429"
      Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(55)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(56)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=3096"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=3016"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=529"
      Splits(0)._ColumnProps(63)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(64)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(66)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(67)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(69)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(8)._ColStyle=20"
      Splits(0)._ColumnProps(71)=   "Column(8).Visible=0"
      Splits(0)._ColumnProps(72)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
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
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=1"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=66,.parent=13,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=54,.parent=13,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=52,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=53,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(68)  =   "Named:id=33:Normal"
      _StyleDefs(69)  =   ":id=33,.parent=0"
      _StyleDefs(70)  =   "Named:id=34:Heading"
      _StyleDefs(71)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(72)  =   ":id=34,.wraptext=-1"
      _StyleDefs(73)  =   "Named:id=35:Footing"
      _StyleDefs(74)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(75)  =   "Named:id=36:Selected"
      _StyleDefs(76)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=37:Caption"
      _StyleDefs(78)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(79)  =   "Named:id=38:HighlightRow"
      _StyleDefs(80)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=39:EvenRow"
      _StyleDefs(82)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(83)  =   "Named:id=40:OddRow"
      _StyleDefs(84)  =   ":id=40,.parent=33"
      _StyleDefs(85)  =   "Named:id=41:RecordSelector"
      _StyleDefs(86)  =   ":id=41,.parent=34"
      _StyleDefs(87)  =   "Named:id=42:FilterBar"
      _StyleDefs(88)  =   ":id=42,.parent=33"
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   8355
      Top             =   3690
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Número da Obra:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   870
      TabIndex        =   19
      Top             =   3810
      Width           =   1890
   End
End
Attribute VB_Name = "TelaMatOrcados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ERRLOOP As ADODB.Error
Dim STRERROR As String

Dim Chave As Integer
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long  ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Sub TelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
End Sub
Private Sub HabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        CmdImportar.Enabled = True
        CmdImprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        CmdImportar.Enabled = False
        CmdImprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
    End If
    CmdSair.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub DesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdImportar.Enabled = False
    'Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    DesabilitaBotoes
    Botao_Fil.Enabled = False
    Set Formulario = TelaMatOrcados
    TelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    TelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If

    HabilitaBotoes
    
    TDBGrid1.SetFocus
End Sub
Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub
Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub
Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub CboMaterial_Change()
    If CboMaterial.Text <> "" Then
        DatMateriais.Recordset.Bookmark = CboMaterial.SelectedItem
        mskCodMaterial.Text = Format(DatMateriais.Recordset.Fields("mate_cd_reduzido").Value, "00000") & _
        "-" & DatMateriais.Recordset.Fields("mate_nr_Digito").Value
    Else
        mskCodMaterial.PromptInclude = False
        mskCodMaterial.Text = ""
        mskCodMaterial.PromptInclude = True
    End If
End Sub

Private Sub CmdAlterar_Click()
    Dim XLO_NOTA As Object
    
    TelaMatOrcados.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "A"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Alteração de Material Orçado"
    PanTipo.Visible = True
    
    'mskCodMaterial.Text = Adodc1.Recordset.Fields("mate_cd_reduzido") & "-" & Adodc1.Recordset.Fields("mate_nr_digito")
    CboMaterial.BoundText = Adodc1.Recordset.Fields("mate_cd_reduzido")
    CboObras.BoundText = Adodc1.Recordset.Fields("cere_tx_NumObra")
    TxtCusto.Text = FunFormtCasaDesc(Adodc1.Recordset.Fields("maor_vl_custo"), 2)
    DtpDtBase.Value = Adodc1.Recordset.Fields("maor_dt_base")
    TxtVlQuantidadeItem.Text = FunFormtCasaDesc(Adodc1.Recordset.Fields("maor_vl_qtdetotal"), 4)
    TxtUnidade.Text = Adodc1.Recordset.Fields("maor_tx_unidade")
    
    mskCodMaterial.Enabled = False
    CboMaterial.Enabled = False
    CboObras.Enabled = False
    
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    TxtCusto.SetFocus
    TelaMatOrcados.MousePointer = vbDefault
End Sub

Private Sub CmdCancelar_Click()
    If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
    PanBotoes.Enabled = True
    PanTipo.Visible = False
    HabilitaBotoes
    'CmdConfirmar.Caption = "Confirmar"
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub
Private Sub CmdConfirmar_Click()
    Dim XLL_ULTPCR          As Long
    Dim XLI_ULTNIVEL        As Integer
    Dim XLI_TAMNIVEL        As Integer
    Dim XLT_TIPO            As String
    Dim XLT_NIVELSUPER      As String
    Dim XLT_ALMOXCENTRAL    As String
    Dim XLT_CONTRESTOQUE    As String
    Dim XLO_EXISTE          As Object
    Dim XLO_ALMOXARIFADO    As Object
    Dim XLO_MATERIAIS       As Object
    Dim XLT_CODESTRUTSM     As String   'Código estruturado do PCR sem máscara
    
    'On Error GoTo MostraErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioCBO(CboObras, "O Número da Obra é Obrigatório") Then Exit Sub
    If FunObrigatorioCBO(CboMaterial, "O Material é Obrigatório") Then Exit Sub
    
    If PanTipo.Tag = "I" Then
        XGT_SQL = "SELECT * FROM MateriaisOrcados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & CboObras.Text & "' AND " & _
                         "mate_cd_Reduzido = " & CboMaterial.BoundText
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            MsgBox "Este Material já foi cadastrado. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboMaterial.SetFocus
            XLO_EXISTE.Close
            Exit Sub
        End If
        XLO_EXISTE.Close
    End If
        
    Conexao.BeginTrans
    If PanTipo.Tag = "I" Then
        XGT_SQL = "INSERT INTO MateriaisOrcados (" & _
                      "empr_cd_empresa, " & _
                      "mate_cd_Reduzido, " & _
                      "cere_tx_NumObra, " & _
                      "maor_vl_custo, " & _
                      "maor_dt_base, " & _
                      "maor_vl_qtdetotal, " & _
                      "maor_tx_unidade) "
        XGT_SQL = XGT_SQL & _
                  "VALUES (" & _
                      CStr(PCodEmpresa) & ", " & _
                      CboMaterial.BoundText & ", '" & _
                      CboObras.Text & "', " & _
                      Str(CSng(TxtCusto.Text)) & ", " & _
                      FunNuloData(DtpDtBase.Value, NomeSgbd) & ", " & _
                      Str(CSng(TxtVlQuantidadeItem.Text)) & ", '" & _
                      TxtUnidade.Text & "')"
        Conexao.Execute XGT_SQL
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) + "/" + CStr((Adodc1.Recordset.RecordCount + 1))
    Else    'Alteração
        XGT_SQL = "UPDATE MateriaisOrcados SET" & _
                        " maor_vl_custo = " & Str(CSng(TxtCusto.Text)) & _
                        ", maor_dt_base = " & FunNuloData(DtpDtBase.Value, NomeSgbd) & _
                        ", maor_vl_qtdetotal = " & Str(CSng(TxtVlQuantidadeItem.Text)) & _
                        ", maor_tx_unidade = '" & FunNulo(TxtUnidade.Text) & "' " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & CboObras.Text & "' AND " & _
                         "mate_cd_Reduzido = " & CboMaterial.BoundText
        Conexao.Execute XGT_SQL
    End If
    Conexao.CommitTrans
    If PanTipo.Tag = "I" Then
        FRM_QUANTID = funOperacaoQuantid("+")
    End If
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    'If PanTipo.Tag <> "I" Then
    '    cboLocalizar.BoundText = PanTipo.Tag
    '    Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    'End If
    
    PanTipo.Visible = False
    PanTipo.Enabled = False
    PanBotoes.Enabled = True
    HabilitaBotoes
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    Exit Sub
    
MostraErro:

   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each ERRLOOP In Conexao.Errors
      STRERROR = "Error #" & ERRLOOP.Number & vbCr & _
         "   " & ERRLOOP.Description & vbCr & _
         "   (Source: " & ERRLOOP.Source & ")" & vbCr & _
         "   (SQL State: " & ERRLOOP.SQLState & ")" & vbCr & _
         "   (NativeError: " & ERRLOOP.NativeError & ")" & vbCr

   MsgBox STRERROR, vbCritical + vbOKOnly, "ATENÇÃO !!!"
   Next

   Resume Next

    
End Sub

Private Sub CmdImportar_Click()
    Dim XLO_PARCELA As Object   'Recordset para abrir as parcelas
    Dim XLT_NUMOBRA As String   'Armazena o Número da Obra
    Dim XLT_MATERIAL As String  'Armazena o código do material
    Dim XLF_CUSTO As Double     'Armazena o custo do material
    Dim XLD_DATABASE As Date    'Data Base do custo apresentado
    Dim XLF_QTDE As Double      'Quantidade Total
    Dim XLT_UNIDADE As String   'Unidade
    Dim XLT_TEXTO As String     'Text do string
    Dim XLT_SQL As String       'Prepara Select
    Dim XLO_EXISTE As Object    'Objeto para verificação dos dados
    Dim XLT_EXISTEMAT As String 'Identifica se existe o material importado
    Dim XLL_CODMATERIAL As Long
       
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.FileName = DlgAbrirFigura.Filter
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName = "" Then
        Unload Me
        Exit Sub
    End If
    
    If DlgAbrirFigura.FileName <> "" Then
        XGT_LOCALARQ = DlgAbrirFigura.FileName
        XGT_ARQUIVO = DlgAbrirFigura.FileTitle
    End If

    Conexao.BeginTrans
    Open XGT_LOCALARQ For Input Access Read As #1
    While Not EOF(1)
       Input #1, XLT_TEXTO

       XLT_NUMOBRA = Trim(Mid(XLT_TEXTO, 1, 7))
       XLT_MATERIAL = Trim(Mid(XLT_TEXTO, 8, 5))
       XLF_CUSTO = CDbl(Mid(XLT_TEXTO, 14, 15))
       XLD_DATABASE = "01/" & Mid(XLT_TEXTO, 29, 2) & "/" & Mid(XLT_TEXTO, 31, 4)
       XLF_QTDE = CDbl(Mid(XLT_TEXTO, 35, 15))
       XLT_UNIDADE = Trim(Mid(XLT_TEXTO, 50, 5))
      
       'Checar existência da Obra no QualiMAT - se não existir emitir mensagem e sair da rotina
        XGT_SQL = "SELECT * FROM CentroResultados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & XLT_NUMOBRA & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            MsgBox "Esta Obra não foi associada a um Centro de Custo. Associe e retorne à importação.", vbCritical + vbOKOnly, "ATENÇÃO"
            XLO_EXISTE.Close
            Conexao.RollbackTrans
            Exit Sub
        End If
        XLO_EXISTE.Close
       
       'Checar existência do Insumo na tabela de materiais - se não existir enviar mensagem,
       'não gravar e continuar com outro insumo
        XLT_EXISTEMAT = "S"
        XGT_SQL = "SELECT * FROM Materiais " & _
                   "WHERE mate_tx_codorcamento = '" & XLT_MATERIAL & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
        If Not XLO_EXISTE.EOF Then
            XLT_EXISTEMAT = "N"
            XLL_CODMATERIAL = XLO_EXISTE!mate_cd_reduzido
            MsgBox "O Material " & XLT_MATERIAL & " não possui associação na tabela de materiais. A importação será realizada sem este material.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
        XLO_EXISTE.Close
      
       'Gravar dados importados
       'Verificar se existe Empresa, NumObra e Material - se existir atualizar, senão criar
        If XLT_EXISTEMAT = "S" Then
            XGT_SQL = "SELECT * FROM MateriaisOrcados " & _
                       "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                             "cere_tx_NumObra = '" & XLT_NUMOBRA & "' AND " & _
                             "mate_cd_Reduzido = " & CStr(XLL_CODMATERIAL)
            SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
            If XLO_EXISTE.EOF Then
                XLO_EXISTE.AddNew
                XLO_EXISTE!empr_cd_empresa = PCodEmpresa
                XLO_EXISTE!mate_cd_reduzido = XLL_CODMATERIAL
                XLO_EXISTE!cere_tx_numobra = XLT_NUMOBRA
            End If
            XLO_EXISTE!maor_vl_custo = XLF_CUSTO
            XLO_EXISTE!maor_dt_base = XLD_DATABASE
            XLO_EXISTE!maor_vl_qtdetotal = XLF_QTDE
            XLO_EXISTE!maor_tx_unidade = XLT_UNIDADE
            
            XLO_EXISTE.Update
            XLO_EXISTE.Close
        End If
            
    Wend
    Conexao.CommitTrans
    MsgBox ("Importacao realizada c/ sucesso !")
Close #1
    
End Sub

Private Sub CmdImprimir_Click()
    DesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Materiais Orçados")
    HabilitaBotoes
End Sub
Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub cmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    DesabilitaBotoes
    
    Set Formulario = TelaMatOrcados
    TelaValoresGlobais "P"
    TelaOrdem.Show 1
    TelaValoresGlobais "G"
    HabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
    
End Sub
Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub
Private Sub CmdExcluir_Click()
    
    If CmdExcluir.Caption = "&Excluir" Then
        'If Not funVerifica_Permissao("FrmExemplo", OrdemRotina) Then Exit Sub
    End If
    Dim Houve_Erro As Integer
    Dim XLT_SQL As String

    Houve_Erro = False
    
    DesabilitaBotoes
    
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical + vbDefaultButton2, "CUIDADO") = vbYes Then 'Confirma exclusão
       On Error GoTo RotuloErro
       
       Conexao.BeginTrans
       XLT_SQL = "DELETE FROM MateriaisOrcados " & _
                   "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND " & _
                         "cere_tx_NumObra = '" & Adodc1.Recordset.Fields("cere_tx_NumObra").Value & "' AND " & _
                         "mate_cd_Reduzido = " & CStr(Adodc1.Recordset.Fields("mate_cd_reduzido").Value)
       Conexao.Execute XLT_SQL
       Conexao.CommitTrans

       If Houve_Erro = False Then
          FRM_QUANTID = funOperacaoQuantid("-")
          subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       End If
    End If
    
    HabilitaBotoes
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   MsgBox "O Material Orçado não pode ser apagado, pois está relacionado com lançamentos da empresa.", vbCritical + vbOKOnly, "ATENÇÃO"
   Houve_Erro = True
   Resume Next
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub
Private Sub CmdInserir_Click()
    Dim XLO_ALMOXARIFADO As Object
    TelaMatOrcados.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanTipo.Enabled = True
    PanTipo.Tag = "I"
    PanTipo.Top = (TDBGrid1.Height - PanTipo.Height) / 2
    PanTipo.Left = (TDBGrid1.Width - PanTipo.Width) / 2
    PanTipo.Caption = " Inserção de Material Orçado"
    PanTipo.Visible = True
    
    mskCodMaterial.Text = "     - "
    CboMaterial.BoundText = ""
    CboObras.BoundText = ""
    TxtCusto.Text = "0"
    DtpDtBase.Value = Now
    TxtVlQuantidadeItem.Text = 0
    TxtUnidade.Text = ""
    
    mskCodMaterial.Enabled = True
    CboMaterial.Enabled = True
    CboObras.Enabled = True
    
    DesabilitaBotoes
    TDBGrid1.Enabled = False
    CboObras.SetFocus
    TelaMatOrcados.MousePointer = vbDefault
End Sub
Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Grava na tabela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
    End If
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


Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaMatOrcados
        TelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        TelaValoresGlobais "G"
    End If
    
    HabilitaBotoes
    
End Sub
Private Sub Form_Activate()
    subrecarregadadosNV Adodc1, "", "cere_tx_NumObra", "", "SELECT * FROM ConsESTMateriaisOrcados WHERE empr_cd_empresa=" & PCodEmpresa
    Set Formulario = TelaMatOrcados
    If Not PRIMEIRAVEZ Then
        TelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
Private Sub Form_Load()
    Set Formulario = TelaMatOrcados
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", "TelaMatOrcados"
    
    xLocalDescricao = "Número da Obra"
    subCarregaDadosNV Adodc1, "", "cere_tx_NumObra", "", "SELECT * FROM ConsESTMateriaisOrcados WHERE empr_cd_empresa=" & PCodEmpresa
        
'MATERIAIS
    XGT_SQL = "SELECT * FROM ConsEstMateriasCombo ORDER BY mate_tx_NomeGenerico"
    subConectarControleDadosNV DatMateriais, XGT_SQL, Estatico
    
'OBRAS
    XGT_SQL = "SELECT cere_tx_NumObra " & _
              "FROM CentroResultados " & _
              "WHERE cere_tx_NumObra is not null AND " & _
                    "empr_cd_empresa = " & CStr(PCodEmpresa) & _
             " ORDER BY cere_tx_NumObra"
    subConectarControleDadosNV DatObras, XGT_SQL, Estatico
    
    
    HabilitaBotoes
    
    filtra_especial = True
    
    TelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

End Sub
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaMatOrcados"
End Sub

Private Sub TxtCusto_GotFocus()
    subSelecionaTXT TxtCusto
End Sub


Private Sub TxtCusto_LostFocus()
    If Not IsNumeric(TxtCusto.Text) Then
        MsgBox "O Custo deste material tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtCusto.Text = FunFormtCasaDesc("0", 0)
    Else
        TxtCusto.Text = FunFormtCasaDesc(TxtCusto.Text, 0)
    End If
End Sub


Private Sub TxtVlQuantidadeItem_GotFocus()
    subSelecionaTXT TxtVlQuantidadeItem
End Sub


Private Sub TxtVlQuantidadeItem_LostFocus()
    If IsNumeric(TxtVlQuantidadeItem.Text) Then
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc(TxtVlQuantidadeItem.Text, 4)
    Else
        MsgBox "O Valor da Quantidade tem de ser um valor Númerico", vbCritical, "ATENÇÃO"
        TxtVlQuantidadeItem.Text = FunFormtCasaDesc("0", 4)
    End If
End Sub


