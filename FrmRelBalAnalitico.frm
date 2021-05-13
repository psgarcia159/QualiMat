VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBalAnalitico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Balanço de Movimento - Analítico por Material"
   ClientHeight    =   3405
   ClientLeft      =   735
   ClientTop       =   2745
   ClientWidth     =   8865
   Icon            =   "FrmRelBalAnalitico.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3405
   ScaleWidth      =   8865
   Begin MSAdodcLib.Adodc DatIndexador 
      Height          =   330
      Left            =   6420
      Top             =   4200
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "DatIndexador"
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
      Left            =   7440
      TabIndex        =   27
      Top             =   3000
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
      Left            =   5880
      TabIndex        =   26
      Top             =   3000
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   2895
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      Begin VB.Frame FraValores 
         Caption         =   "Indexador"
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   1920
         TabIndex        =   32
         Top             =   2160
         Width           =   2055
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "FrmRelBalAnalitico.frx":2AFA
            Height          =   315
            Left            =   120
            TabIndex        =   33
            Top             =   240
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparIndex 
            Height          =   315
            Left            =   1560
            TabIndex        =   34
            Top             =   240
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalAnalitico.frx":2B15
            Picture         =   "FrmRelBalAnalitico.frx":2F67
         End
      End
      Begin VB.Frame FraNatMaterial 
         Caption         =   "Natureza do Material "
         Height          =   1245
         Left            =   120
         TabIndex        =   28
         Top             =   1560
         Width           =   1755
         Begin VB.CheckBox ChkComprado 
            Caption         =   "Comprado"
            Height          =   250
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   1455
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doado"
            Height          =   250
            Left            =   120
            TabIndex        =   30
            Top             =   540
            Width           =   1455
         End
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignado"
            Height          =   250
            Left            =   120
            TabIndex        =   29
            Top             =   840
            Width           =   1455
         End
      End
      Begin VB.Frame FraNomeMaterial 
         Caption         =   "Apresenta a Descrição do Material Por: "
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   4020
         TabIndex        =   23
         Top             =   2160
         Width           =   4455
         Begin VB.OptionButton OptGenerico 
            Caption         =   "Nome Generico"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   1620
            TabIndex        =   25
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton OptBasico 
            Caption         =   "Identificação"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   24
            Top             =   240
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin VB.Frame FraApresentaTotal 
         Caption         =   " Apresenta Sub Total "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   1980
         TabIndex        =   15
         Top             =   1560
         Width           =   1995
         Begin VB.OptionButton OptSubTotalNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   960
            TabIndex        =   17
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptSubTotalSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   16
            Top             =   200
            Width           =   735
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   4020
         TabIndex        =   18
         Top             =   1560
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   20
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   20447233
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   22
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   20447233
            CurrentDate     =   37426
         End
         Begin VB.Label LblInicio 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   260
            Width           =   465
         End
         Begin VB.Label LblFim 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Fim:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2400
            TabIndex        =   21
            Top             =   260
            Width           =   315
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
            MouseIcon       =   "FrmRelBalAnalitico.frx":3079
            Picture         =   "FrmRelBalAnalitico.frx":34CB
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelBalAnalitico.frx":35DD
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
      Begin Threed.SSPanel PanCategoria 
         Height          =   840
         Left            =   120
         TabIndex        =   6
         Top             =   680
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
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmRelBalAnalitico.frx":35FB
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
            MouseIcon       =   "FrmRelBalAnalitico.frx":3616
            Picture         =   "FrmRelBalAnalitico.frx":3A68
         End
         Begin MSDataListLib.DataCombo CboMaterial 
            Bindings        =   "FrmRelBalAnalitico.frx":3B7A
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
            MouseIcon       =   "FrmRelBalAnalitico.frx":3B95
            Picture         =   "FrmRelBalAnalitico.frx":3FE7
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
      End
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   240
      Top             =   4200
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
      Left            =   2640
      Top             =   4200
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
      Left            =   5040
      Top             =   4200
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
End
Attribute VB_Name = "FrmRelBalAnalitico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFT_ALMOXARIFADO As String
Dim XFT_RELATORIO As String
Private Sub CboAlmoxarifado_Change()
    If CboAlmoxarifado.Text <> "" Then
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = DatAlmoxarifado.Recordset.Fields("cere_cd_Estruturado")
        MskAlmoxarifado.Mask = pPCRmascara
    Else
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = ""
        MskAlmoxarifado.Mask = pPCRmascara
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
Private Sub cmdCancelar_Click()
    Unload Me
End Sub
Private Sub cmdImprimir_Click()
    'variaveis
    Dim XLT_CONSULTA        As String
    Dim XLL_CODMOEDA        As Integer
    Dim XLO_MOEDA           As ADODB.Recordset
    
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String
    Dim XLT_FILTRPERIODOACUM    As String

    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Dim XLT_FILTRONATMAT    As String
    Dim XLT_TEXTONATMAT     As String
    
    Dim XLT_SQLa            As String
    
    Screen.MousePointer = vbHourglass
    
    If ChkComprado.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkConsignado.Value = 0 Then
        MsgBox "Selecione pelo menos uma Natureza do Material", _
        vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    'SELECIONA A CONSULTA

    XLT_CONSULTA = "ConsESTRelBalancoGeralSM"
    XLL_CODMOEDA = 0
    If CboIndexador.Text <> "" Then
        XLL_CODMOEDA = 1
        If DatIndexador.Recordset.Fields("moed_tx_Indexacao") = "D" Then
            XLT_CONSULTA = "ConsESTRelBalancoGeral"
        Else
            XLT_CONSULTA = "ConsESTRelBalancoGeralMes"
        End If
    End If
       
    'Seleciona a Moeda, caso nao tenha nehuma, pega uma qualquer
    If CboIndexador.Text <> "" Then
      XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
    End If
        
    XLT_SQLa = "SELECT " & _
                "mate_cd_reduzido, UnidadePadrao, mate_tx_NomeBase, mate_tx_NomeGenerico, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN 0 END), 0) AS TotalE, " & _
                "isnull(SUM(CASE tipo WHEN 'S' THEN QtdFinal WHEN 'E' THEN 0 END), 0) AS TotalS, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0) AS Total, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN (CASE NatItem WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                "   WHEN 'S' THEN (CASE NatItem WHEN 'N' THEN (- 1 * QtdFinal) ELSE 0 END) END), 0) AS SaldoNormal, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN (CASE NatItem WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                "   WHEN 'S' THEN (CASE NatItem WHEN 'D' THEN (- 1 * QtdFinal) ELSE 0 END) END), 0) AS SaldoDoado, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN (CASE NatItem WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                "   WHEN 'S' THEN (CASE NatItem WHEN 'C' THEN (- 1 * QtdFinal) ELSE 0 END) END), 0) AS SaldoConsignado, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN 0 END), 0) AS TotVAlE, " & _
                "isnull(SUM(CASE tipo WHEN 'S' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'E' THEN 0 END), 0) AS TotVALS, " & _
                "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN (- 1 * QtdFinal*valorunitario/cota_vl_valor) END), 0) AS TotVALOR "

    If XLL_CODMOEDA <> 0 Then
        XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & _
                    " WHERE (" & _
                        XLT_CONSULTA & ".NatOperacao <> '7') AND (" & _
                        XLT_CONSULTA & ".moed_cd_CodMoeda=" & XLL_CODMOEDA & ") AND (" & _
                        XLT_CONSULTA & ".empr_cd_empresa=" & CStr(PCodEmpresa) & ")"
        XLT_SQLa = XLT_SQLa & " FROM " & XLT_CONSULTA & _
                    " WHERE (" & _
                        XLT_CONSULTA & ".NatOperacao <> '7') AND (" & _
                        XLT_CONSULTA & ".moed_cd_CodMoeda=" & XLL_CODMOEDA & ") AND (" & _
                        XLT_CONSULTA & ".empr_cd_empresa=" & CStr(PCodEmpresa) & ")"
    Else
        XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & _
                    " WHERE (" & _
                        XLT_CONSULTA & ".NatOperacao <> '7') AND (" & _
                        XLT_CONSULTA & ".empr_cd_empresa=" & CStr(PCodEmpresa) & ")"
        XLT_SQLa = XLT_SQLa & " FROM " & XLT_CONSULTA & _
                    " WHERE (" & _
                        XLT_CONSULTA & ".NatOperacao <> '7') AND (" & _
                        XLT_CONSULTA & ".empr_cd_empresa=" & CStr(PCodEmpresa) & ")"
    End If
    'PERIODO
    XLT_FILTRPERIODO = ""
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/YY") & _
                            " a " & Format(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
        XLT_FILTRPERIODOACUM = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"
        XLT_FILTRPERIODOACUM = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
        XLT_FILTRPERIODOACUM = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData(CDate("01/01/1900"), NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""
        XLT_FILTRPERIODOACUM = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData(CDate("01/01/1900"), NomeSgbd) & ")"

    End If

    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
        XLT_FILTRALMOXAR = " AND ((Tipo = 'S' AND " & XLT_CONSULTA & ".CodPcrOrigem= '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "') " & _
                           " OR (Tipo = 'E' AND " & XLT_CONSULTA & ".CodPcrDestino= '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "'))"
    Else
        XLT_TEXTOALMOXAR = ""
        XLT_FILTRALMOXAR = ""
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

    'NATUREZA DO MATERIAL
    XLT_FILTRONATMAT = ""
    If ChkComprado.Value = 1 Then
        XLT_FILTRONATMAT = " AND (" & XLT_CONSULTA & ".NatItem ='N'"
        XLT_TEXTONATMAT = "Natureza do Material: Comprado"
    End If
    If ChkDoado.Value = 1 Then
        If FunNulo(XLT_FILTRONATMAT) = "" Then
            XLT_FILTRONATMAT = " AND (" & XLT_CONSULTA & ".NatItem ='D'"
            XLT_TEXTONATMAT = "Natureza do Material: Doado"
        Else
            XLT_FILTRONATMAT = XLT_FILTRONATMAT & " OR " & XLT_CONSULTA & ".NatItem ='D'"
            XLT_TEXTONATMAT = XLT_TEXTONATMAT & ", Doado"
        End If
    End If
    If ChkConsignado.Value = 1 Then
        If FunNulo(XLT_FILTRONATMAT) = "" Then
            XLT_FILTRONATMAT = " AND (" & XLT_CONSULTA & ".NatItem ='C'"
            XLT_TEXTONATMAT = "Natureza do Material: Consignado"
        Else
            XLT_FILTRONATMAT = XLT_FILTRONATMAT & " OR " & XLT_CONSULTA & ".NatItem ='C'"
            XLT_TEXTONATMAT = XLT_TEXTONATMAT & ", Consignado"
        End If
    End If
    XLT_FILTRONATMAT = XLT_FILTRONATMAT & ")"
    
    'CRIA query relatorio
    XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRALMOXAR & _
        XLT_FILTRCATEGOR & XLT_FILTRMATERIA & XLT_FILTRONATMAT
    If XFT_RELATORIO = "R" Then
        XGT_SQL = XLT_SQLa & XLT_FILTRPERIODO & XLT_FILTRALMOXAR & _
            XLT_FILTRCATEGOR & XLT_FILTRMATERIA & XLT_FILTRONATMAT
    End If
    
    'ORDENAÇÃO POR NOME DO MATERIAL
    If XFT_RELATORIO <> "R" Then
        If OptBasico.Value = True Then
            XGT_SQL = XGT_SQL & " ORDER BY mate_tx_NomeBase, Data, tipo"
        Else
            XGT_SQL = XGT_SQL & " ORDER BY mate_tx_NomeGenerico, Data, tipo "
        End If
    Else
        XGT_SQL = XGT_SQL & " GROUP BY mate_cd_reduzido, UnidadePadrao, mate_tx_NomeBase, mate_tx_NomeGenerico "
        If OptBasico.Value = True Then
            XGT_SQL = XGT_SQL & " ORDER BY mate_tx_NomeBase "
        Else
            XGT_SQL = XGT_SQL & " ORDER BY mate_tx_NomeGenerico "
        End If
    End If

    'abre query
    SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico

    If XGO_QUERYREL.RecordCount = 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "Não Existem Registros com os Filtros Selecionados", _
        vbCritical + vbApplicationModal, "ATENÇÃO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If

    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico
    
    'Abre Query do Sub Relatorio
    XLT_SQLa = XLT_SQLa & XLT_FILTRPERIODOACUM & XLT_FILTRALMOXAR & _
        XLT_FILTRCATEGOR & XLT_FILTRMATERIA & XLT_FILTRONATMAT
    XLT_SQLa = XLT_SQLa & " GROUP BY mate_cd_reduzido, UnidadePadrao, mate_tx_NomeBase, mate_tx_NomeGenerico "
    SubQOpenRecordset XGO_QUERYBAL, XLT_SQLa, Estatico
    
    
    'ABRE O RELATORIO
    If XFT_RELATORIO <> "R" Then
        If FrmRelBalAnalitico.Tag = "H" Then
            FrmVisRelatorios.Caption = "Relatório de Balanço de Movimento - Analítico por Material"
            
            If UCase(PCliente) = "COSTA ANDRADE" Then
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalHistMateriais_CA.rpt", 1)
            Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalHistMateriais.rpt", 1)
            End If
        Else
            FrmVisRelatorios.Caption = "Relatório de Histórico de Movimento - por Material"
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalAnaMateriais.rpt", 1)
        End If
    Else
        FrmVisRelatorios.Caption = "Relatório de Balanço de Movimento - Sintético por Material"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalResPeriodo.rpt", 1)
    End If
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1

    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)

    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)

    'Almoxarifado
    If FunNulo(XLT_TEXTOALMOXAR) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)
    End If

    'Categoria
    XGR_RELATORIO.FormulaFields.GetItemByName("Categoria").Text = Chr(34) & XLT_TEXTOCATEGOR & Chr(34)
    
    'Material
    XGR_RELATORIO.FormulaFields.GetItemByName("Material").Text = Chr(34) & XLT_TEXTOMATERIA & Chr(34)
    
    'natureza do Material
    XGR_RELATORIO.FormulaFields.GetItemByName("NatMaterial").Text = Chr(34) & XLT_TEXTONATMAT & Chr(34)
    
    'nome do material
    If OptBasico.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("MaterialTipoNome").Text = Chr(34) & "B" & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("MaterialTipoNome").Text = Chr(34) & "G" & Chr(34)
    End If

 If CboIndexador.Text <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & DatIndexador.Recordset.Fields("moed_tx_Descricao") & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If

    'subtotal
    If XFT_RELATORIO <> "R" Then
        If OptSubTotalSim.Value = True Then
            XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "S" & Chr(34)
        Else
            XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "N" & Chr(34)
        End If
    End If

    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYBAL, "SubRelAnaMateriais"

    'apresenta relatorio
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub
Private Sub CmdLimpaMaterial_Click()
    CboMaterial.BoundText = ""
End Sub

Private Sub CmdLimparIndex_Click()
  CboIndexador.Text = ""
  CboIndexador.BoundText = ""
End Sub

Private Sub CmdLimpCategoria_Click()
    CboCategoria.BoundText = ""
End Sub
Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    If XFT_RELATORIO = "R" Then
        Set Formulario = TelaRelBalResPeriodo
    Else
        Set Formulario = FrmRelBalAnalitico
    End If
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
End Sub
Private Sub Form_Load()
    If XFormulario = "TelaRelBalResPeriodo" Then
        Set Formulario = TelaRelBalResPeriodo
        XFT_RELATORIO = "R"
        FraApresentaTotal.Visible = False
        TelaRelBalResPeriodo.Caption = "Relatório de Balanço de Movimento - Sintético por Material"
    Else
        Set Formulario = FrmRelBalAnalitico
        XFT_RELATORIO = "A"
        FraApresentaTotal.Visible = True
        FrmRelBalAnalitico.Caption = "Relatório de Balanço de Movimento - Analítico por Material"
    End If
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S'"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico

    'PEGA O ALMOXARIFADO CENTRAL
    DatAlmoxarifado.Recordset.Filter = "cere_bl_AlmoxCentral='S'"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_estruturado
    DatAlmoxarifado.Recordset.Filter = ""
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'Carrega Indedxadores
    XGT_SQL = "SELECT * FROM Moedas"
    subConectarControleDadosNV DatIndexador, XGT_SQL, Estatico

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

    'data
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
    'natureza material
    ChkComprado.Value = 1
    
End Sub
Private Sub MskAlmoxarifado_GotFocus()
    subSelecionaMSK MskAlmoxarifado
End Sub
Private Sub MskAlmoxarifado_LostFocus()
    If Len(Trim(MskAlmoxarifado.Text)) <> 0 Then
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
