VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBalResCategoria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Balanço de Movimento - Sintético por Categoria"
   ClientHeight    =   3615
   ClientLeft      =   2085
   ClientTop       =   2175
   ClientWidth     =   8910
   Icon            =   "FrmRelBalResCategoria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3615
   ScaleWidth      =   8910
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
      TabIndex        =   15
      Top             =   3180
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
      Left            =   5760
      TabIndex        =   14
      Top             =   3180
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   3045
      Left            =   128
      TabIndex        =   0
      Top             =   60
      Width           =   8655
      Begin VB.Frame FraValores 
         Caption         =   "Indexador"
         ForeColor       =   &H00000000&
         Height          =   660
         Left            =   4020
         TabIndex        =   25
         Top             =   2340
         Width           =   2415
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "FrmRelBalResCategoria.frx":2AFA
            Height          =   315
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparIndexador 
            Height          =   315
            Left            =   1920
            TabIndex        =   27
            Top             =   240
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalResCategoria.frx":2B15
            Picture         =   "FrmRelBalResCategoria.frx":2F67
         End
      End
      Begin VB.Frame FraNatMaterial 
         Caption         =   "Natureza do Material "
         Height          =   1190
         Left            =   180
         TabIndex        =   21
         Top             =   1680
         Width           =   1815
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignado"
            Height          =   250
            Left            =   120
            TabIndex        =   24
            Top             =   840
            Width           =   1455
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doado"
            Height          =   250
            Left            =   120
            TabIndex        =   23
            Top             =   540
            Width           =   1455
         End
         Begin VB.CheckBox ChkComprado 
            Caption         =   "Comprado"
            Height          =   250
            Left            =   120
            TabIndex        =   22
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   4020
         TabIndex        =   9
         Top             =   1680
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   11
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   60358657
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   13
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   60358657
            CurrentDate     =   37426
         End
         Begin VB.Label LblInicio 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   10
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
            TabIndex        =   12
            Top             =   260
            Width           =   315
         End
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   900
         Left            =   120
         TabIndex        =   1
         Top             =   700
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   1587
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
            Bindings        =   "FrmRelBalResCategoria.frx":3079
            Height          =   330
            Left            =   3600
            TabIndex        =   4
            Top             =   120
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
            TabIndex        =   3
            Top             =   120
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   20
            Mask            =   "XXXXXXXXXXXXXXXXXXXX"
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimpaCategoria 
            Height          =   315
            Left            =   7800
            TabIndex        =   5
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalResCategoria.frx":3094
            Picture         =   "FrmRelBalResCategoria.frx":34E6
         End
         Begin Threed.SSCommand cmdLimpaNivel 
            Height          =   315
            Left            =   7800
            TabIndex        =   8
            Top             =   480
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalResCategoria.frx":35F8
            Picture         =   "FrmRelBalResCategoria.frx":3A4A
         End
         Begin MSDataListLib.DataCombo CboNivel 
            Bindings        =   "FrmRelBalResCategoria.frx":3B5C
            Height          =   330
            Left            =   1200
            TabIndex        =   7
            Top             =   480
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "cate_cd_UltNivel"
            BoundColumn     =   "cate_cd_UltNivel"
            Text            =   "CboNivel"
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
         Begin VB.Label LblNivel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nível:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   6
            Top             =   540
            Width           =   435
         End
         Begin VB.Label LblCategoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Categoria:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   405
            TabIndex        =   2
            Top             =   165
            Width           =   720
         End
      End
      Begin Threed.SSPanel PanAlmoxarifado 
         Height          =   465
         Left            =   120
         TabIndex        =   16
         Top             =   200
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
            TabIndex        =   17
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalResCategoria.frx":3B73
            Picture         =   "FrmRelBalResCategoria.frx":3FC5
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelBalResCategoria.frx":40D7
            Height          =   315
            Left            =   2400
            TabIndex        =   18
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
            TabIndex        =   19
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
            TabIndex        =   20
            Top             =   140
            Width           =   945
         End
      End
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   360
      Top             =   4920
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
      Left            =   2760
      Top             =   4920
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
   Begin MSAdodcLib.Adodc DatNivel 
      Height          =   330
      Left            =   5160
      Top             =   4920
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
      Caption         =   "DatNivel"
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
   Begin MSAdodcLib.Adodc DatIndexador 
      Height          =   330
      Left            =   4800
      Top             =   4320
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
      Caption         =   "DatIndedxador"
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
Attribute VB_Name = "FrmRelBalResCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFT_ALMOXARIFADO As String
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
        MskCategoria.PromptInclude = False
        MskCategoria.Text = DatCategoria.Recordset.Fields("cate_cd_Estruturado")
        MskCategoria.PromptInclude = True
        CboNivel.BoundText = DatCategoria.Recordset.Fields("cate_cd_UltNivel")
        CboNivel.Enabled = False
        cmdLimpaNivel.Enabled = False
        LblNivel.Enabled = False
    Else
        MskCategoria.Mask = ""
        MskCategoria.Text = ""
        MskCategoria.Mask = pCategoriaMascara
        CboNivel.BoundText = ""
        CboNivel.Enabled = True
        cmdLimpaNivel.Enabled = True
        LblNivel.Enabled = True
    End If
End Sub

Private Sub CboIndexador_Change()

If Not IsNull(CboIndexador.SelectedItem) Then
    DatIndexador.Recordset.Bookmark = CboIndexador.SelectedItem
End If

End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    'variaveis
    Dim XLT_CONSULTA
    Dim XLL_CODMOEDA        As Integer
    Dim XLO_MOEDA           As ADODB.Recordset
       
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String
    Dim XLT_FILTRPERSALD    As String
    
    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_FILTRCATEGORpr  As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    Dim XLO_CATEGORIA       As Object
    Dim XLI_TAMANHO         As Integer
    
    Dim XLT_TEXTONIVEL      As String
    Dim XLT_FILTRNIVEL      As String
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Dim XLT_FILTRONATMAT    As String
    Dim XLT_TEXTONATMAT     As String
    
    Screen.MousePointer = vbHourglass
    
    If ChkComprado.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkConsignado.Value = 0 Then
        MsgBox "Selecione pelo menos uma Natureza do Material", _
        vbCritical, vbApplicationModal + vbOKOnly, "ATENÇÃO"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
        
    'SELECIONA A CONSULTA
    XLT_CONSULTA = "consESTRelBalancoGeralSM"
    XLL_CODMOEDA = 0
    If CboIndexador.Text <> "" Then
        XLT_CONSULTA = "consESTRelBalancoGeral"
        XLL_CODMOEDA = 1
        If DatIndexador.Recordset.Fields("moed_tx_Indexacao") = "M" Then
            XLT_CONSULTA = "ConsESTRelBalancoGeralMes"
        End If
    End If
    
    'SELECIONA MOEDA PADRAO
    If CboIndexador.Text <> "" Then
      XLL_CODMOEDA = DatIndexador.Recordset.Fields("moed_cd_CodMoeda")
    End If
    
    'categoria
    XLT_FILTRCATEGOR = " AND " & XLT_CONSULTA & ".cate_cd_Estruturado  LIKE (rtrim(left(categorias.cate_cd_Estruturado,categorias.cate_nr_TamNivel)) + '%')"
    If CboCategoria.BoundText <> "" Then
        XLT_FILTRCATEGORpr = "(cate_cd_Estruturado LIKE '" & Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), DatCategoria.Recordset.Fields("cate_nr_TamNivel")) & "%')"
        XLT_TEXTOCATEGOR = "Categoria: " & CboCategoria.Text
        'XLT_FILTRCATEGOR = "(" & XLT_FILTRCATEGOR & ")"
    Else
        XLT_FILTRCATEGORpr = "True"
        XLT_TEXTOCATEGOR = "Categoria: Geral"
        'XLT_FILTRCATEGOR = ""
    End If
    
    If CboNivel.BoundText <> "" Then
        XLT_FILTRNIVEL = " AND ConsESTRelCategoria.cate_cd_UltNivel <=" & CboNivel.BoundText
        XLT_TEXTONIVEL = "Até o Nível: " & Trim(Str(CboNivel.BoundText))
    Else
        XLT_FILTRNIVEL = ""
        XLT_TEXTONIVEL = "Todos os Níveis"
    End If
    
    'PERIODO PARA ENTRADAS E SAIDAS
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/yy") & _
                            " a " & Format(DtpFim.Value, "dd/MM/yy")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""
    End If

    'PERIODO PARA SALDO
    If FunNulo(DtpInicio.Value) <> "" Then
        XLT_FILTRPERSALD = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"
    Else
        XLT_FILTRPERSALD = " AND (" & XLT_CONSULTA & ".Data < " & FunNuloData("01/01/0001", NomeSgbd) & ")"
    End If
    
'    'almoxarifado
'    If CboAlmoxarifado.BoundText <> "" Then
'        XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".PcrEntrada = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
'        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
'    Else
'        XLT_FILTRALMOXAR = ""
'        XLT_TEXTOALMOXAR = ""
'    End If
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
        XLT_FILTRALMOXAR = " AND ((Tipo = 'S' AND " & XLT_CONSULTA & ".CodPcrOrigem= '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "') " & _
                           " OR (Tipo = 'E' AND " & XLT_CONSULTA & ".CodPcrDestino= '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "'))"
    Else
        XLT_TEXTOALMOXAR = ""
        XLT_FILTRALMOXAR = ""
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
    

    'Abre Query do Relatório
    XGT_SQL = "SELECT Categorias.*, " & CStr(PCodEmpresa) & " AS empr_cd_empresa, " & _
                "ISNULL((SELECT SUM(QtdFinal*ValorUnitario) " & _
                   "FROM " & XLT_CONSULTA & _
                  " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa = " & PCodEmpresa & ") " & _
                         XLT_FILTRPERSALD & XLT_FILTRALMOXAR & XLT_FILTRONATMAT & _
                         " AND Tipo = 'E' " & _
                         XLT_FILTRCATEGOR & "),0) AS ENTRADA_ANT, "
    XGT_SQL = XGT_SQL & "ISNULL((SELECT SUM(QtdFinal*ValorUnitario) " & _
                   "FROM " & XLT_CONSULTA & _
                  " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa = " & PCodEmpresa & ") " & _
                         XLT_FILTRPERSALD & XLT_FILTRALMOXAR & XLT_FILTRONATMAT & _
                         " AND Tipo = 'S' " & _
                         XLT_FILTRCATEGOR & "),0) AS SAIDA_ANT, "
    XGT_SQL = XGT_SQL & "ISNULL((SELECT SUM(QtdFinal*ValorUnitario) " & _
                   "FROM " & XLT_CONSULTA & _
                  " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa = " & PCodEmpresa & ") " & _
                         XLT_FILTRPERIODO & XLT_FILTRALMOXAR & XLT_FILTRONATMAT & _
                         " AND Tipo = 'E' " & _
                         XLT_FILTRCATEGOR & "),0) AS ENTRADA, "
    XGT_SQL = XGT_SQL & "ISNULL((SELECT SUM(QtdFinal*ValorUnitario) " & _
                   "FROM " & XLT_CONSULTA & _
                  " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa = " & PCodEmpresa & ") " & _
                         XLT_FILTRPERIODO & XLT_FILTRALMOXAR & XLT_FILTRONATMAT & _
                         " AND Tipo = 'S' " & _
                         XLT_FILTRCATEGOR & "),0) AS SAIDA "
    XGT_SQL = XGT_SQL & " FROM Categorias "
    If XLT_FILTRCATEGORpr <> "True" Then
        XGT_SQL = XGT_SQL & " WHERE " & XLT_FILTRCATEGORpr
    End If
    XGT_SQL = XGT_SQL & " ORDER BY Categorias.cate_cd_estruturado "
    SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico
    
    
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico
    
    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Balanço de Movimento - Sintético por Categoria"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalResCategoria.rpt")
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
    
    'Nivel
    XGR_RELATORIO.FormulaFields.GetItemByName("Nivel").Text = Chr(34) & XLT_TEXTONIVEL & Chr(34)
    
    'natureza do Material
    XGR_RELATORIO.FormulaFields.GetItemByName("NatMaterial").Text = Chr(34) & XLT_TEXTONATMAT & Chr(34)
    
    'Valor Indexado
    If CboIndexador.Text <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & funNomeMoeda() & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If

    
    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    
    'APRESENTA relatorio principal
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub

Private Sub cmdLimpaNivel_Click()
    CboNivel.BoundText = ""
End Sub

Private Sub CmdLimpaCategoria_Click()
    CboCategoria.BoundText = ""
End Sub

Private Sub CmdLimparIndexador_Click()
CboIndexador.Text = ""
CboIndexador.BoundText = ""
End Sub

Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    Set Formulario = FrmRelBalResCategoria
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
    
   

End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelBalResCategoria
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S' ORDER BY cere_tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico

    'PEGA O ALMOXARIFADO CENTRAL
    DatAlmoxarifado.Recordset.Filter = "cere_bl_AlmoxCentral='S'"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_estruturado
    DatAlmoxarifado.Recordset.Filter = ""
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'carrega categorias
    XGT_SQL = "SELECT * FROM ConsGENCatCombo ORDER BY cate_cd_Estruturado"
    subConectarControleDadosNV DatCategoria, XGT_SQL, Estatico
    CboCategoria.BoundText = ""
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
    
    'Carrega Indedxadores
    XGT_SQL = "SELECT * FROM Moedas"
    subConectarControleDadosNV DatIndexador, XGT_SQL, Estatico
    
    'Carrega Niveis
    XGT_SQL = "SELECT DISTINCT cate_cd_UltNivel FROM Categorias ORDER BY cate_cd_UltNivel"
    subConectarControleDadosNV DatNivel, XGT_SQL, Estatico
    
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
    MskAlmoxarifado.PromptInclude = False
    If Len(Trim(MskAlmoxarifado.Text)) <> 0 Then
        MskAlmoxarifado.Text = Format(MskAlmoxarifado.Text, Replace(pPCRmascara, "9", "0"))
        MskAlmoxarifado.PromptInclude = True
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


