VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelEntrCategoria 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Relação de Entradas de Materiais - Resumo por Categoria"
   ClientHeight    =   4665
   ClientLeft      =   2085
   ClientTop       =   2130
   ClientWidth     =   8865
   Icon            =   "FrmRelEntrCategoria.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   8865
   ShowInTaskbar   =   0   'False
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
      TabIndex        =   31
      Top             =   4200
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
      TabIndex        =   30
      Top             =   4200
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   4000
      Left            =   105
      TabIndex        =   0
      Top             =   60
      Width           =   8655
      Begin VB.Frame FraNatureza 
         Caption         =   " Natureza "
         ForeColor       =   &H00800000&
         Height          =   2055
         Left            =   120
         TabIndex        =   14
         Top             =   1800
         Width           =   2715
         Begin VB.CheckBox ChkInventario 
            Caption         =   "Ajusto de Inventário"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   21
            Top             =   1680
            Width           =   1815
         End
         Begin VB.CheckBox ChkApl 
            Caption         =   "Aplicação Direta"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   20
            Top             =   1440
            Width           =   1575
         End
         Begin VB.CheckBox ChkTransferencia 
            Caption         =   "Transferência"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   19
            Top             =   1200
            Width           =   1575
         End
         Begin VB.CheckBox ChkDevolucao 
            Caption         =   "Devolução Centro de Custro"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   18
            Top             =   960
            Width           =   2415
         End
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignado"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   720
            Width           =   1815
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doado"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   16
            Top             =   480
            Width           =   1575
         End
         Begin VB.CheckBox ChkNormal 
            Caption         =   "Normal"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   240
            TabIndex        =   15
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame FraValores 
         Caption         =   " Valores Indexados "
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   4080
         TabIndex        =   22
         Top             =   2527
         Width           =   1815
         Begin VB.OptionButton OptIndexNao 
            Caption         =   "&Não"
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   960
            TabIndex        =   24
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptIndexSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   240
            TabIndex        =   23
            Top             =   200
            Width           =   735
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   4080
         TabIndex        =   25
         Top             =   1800
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   27
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   24444929
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   29
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   24444929
            CurrentDate     =   37426
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   26
            Top             =   260
            Width           =   465
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Fim:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   2400
            TabIndex        =   28
            Top             =   260
            Width           =   315
         End
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   900
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   1587
         _StockProps     =   15
         BackColor       =   12632256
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
            Bindings        =   "FrmRelEntrCategoria.frx":0442
            Height          =   330
            Left            =   3600
            TabIndex        =   9
            Top             =   120
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   582
            _Version        =   393216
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
            Top             =   120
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
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrCategoria.frx":045D
            Picture         =   "FrmRelEntrCategoria.frx":08AF
         End
         Begin Threed.SSCommand cmdLimpaNivel 
            Height          =   315
            Left            =   7800
            TabIndex        =   13
            Top             =   480
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrCategoria.frx":09C1
            Picture         =   "FrmRelEntrCategoria.frx":0E13
         End
         Begin MSDataListLib.DataCombo CboNivel 
            Bindings        =   "FrmRelEntrCategoria.frx":0F25
            Height          =   330
            Left            =   1200
            TabIndex        =   12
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
            BackColor       =   &H00C0C0C0&
            Caption         =   "Nível:"
            ForeColor       =   &H80000002&
            Height          =   195
            Left            =   690
            TabIndex        =   11
            Top             =   540
            Width           =   435
         End
         Begin VB.Label LblCategoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Categoria:"
            ForeColor       =   &H80000002&
            Height          =   195
            Left            =   405
            TabIndex        =   7
            Top             =   165
            Width           =   720
         End
      End
      Begin Threed.SSPanel SSPanel1 
         Height          =   540
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   952
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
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
            Top             =   120
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrCategoria.frx":0F3C
            Picture         =   "FrmRelEntrCategoria.frx":138E
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelEntrCategoria.frx":14A0
            Height          =   315
            Left            =   2400
            TabIndex        =   4
            Top             =   120
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "cere_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskAlmoxarifado 
            Height          =   315
            Left            =   1200
            TabIndex        =   3
            Top             =   120
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label LblAlmoxarifado 
            Alignment       =   1  'Right Justify
            Caption         =   "Almoxarifado:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   2
            Top             =   180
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
End
Attribute VB_Name = "FrmRelEntrCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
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
Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    'variaveis
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String
    
    Dim XLT_TEXTONATUREZ    As String
    Dim XLT_FILTRNATUREZ    As String
    
    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    Dim XLO_CATEGORIA       As Object
    Dim XLI_TAMANHO         As Integer
    
    Dim XLT_TEXTONIVEL      As String
    Dim XLT_FILTRNIVEL      As String
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Dim XLT_CONSULTA
    
'=====================================================================================================================
    If ChkNormal.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkDevolucao.Value = 0 And _
       ChkTransferencia.Value = 0 And _
       ChkApl.Value = 0 And _
       ChkInventario.Value = 0 Then
        MsgBox "Seleciona pelo menos uma Natureza", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If

'=====================================================================================================================
    'categoria
    If CboCategoria.BoundText <> "" Then
        XLT_FILTRCATEGOR = ""
        XLI_TAMANHO = Len(Trim(MskCategoria.Text))
        XLI_POSICAONIVEL = 0
        For XGI_INDICE = 1 To CboNivel.BoundText
            XLI_POSICAONIVEL = InStr(XLI_POSICAONIVEL + 1, DatCategoria.Recordset.Fields("cate_cd_Estruturado"), ".")
            XLT_CODESTRUTURA = Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_POSICAONIVEL)
            XGT_SQL = "SELECT * FROM Categorias WHERE (LEFT(cate_cd_Estruturado," & Len(XLT_CODESTRUTURA) & _
                           ") = '" & XLT_CODESTRUTURA & "') AND (cate_cd_UltNivel=" & XGI_INDICE & ")"
            subQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
            If XLT_FILTRCATEGOR = "" Then
                XLT_FILTRCATEGOR = " WHERE (LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & _
                XLI_TAMANHO & ")='" & Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
            Else
                XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & _
                " OR LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & XLI_TAMANHO & ")='" & _
                Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
            End If
            XLO_CATEGORIA.Close
        Next
        XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & ")"
    Else
        XLT_FILTRCATEGOR = ""
        XLT_TEXTOCATEGOR = "Categoria: Geral"
    End If
    
    If CboNivel.BoundText <> "" Then
        If XLT_FILTRCATEGOR <> "" Then
            XLT_FILTRNIVEL = " AND ConsESTRelCategoria.cate_cd_UltNivel <=" & CboNivel.BoundText
        Else
            XLT_FILTRNIVEL = " WHERE ConsESTRelCategoria.cate_cd_UltNivel <=" & CboNivel.BoundText
        End If
        XLT_TEXTONIVEL = "Até o Nível: " & Trim(Str(CboNivel.BoundText))
    Else
        XLT_FILTRNIVEL = ""
        XLT_TEXTONIVEL = "Todos os Níveis"
    End If
'=====================================================================================================================
    'ABRE A QUERY
    XGT_SQL = "SELECT * FROM ConsESTRelCategoria"
    XGT_SQL = XGT_SQL & XLT_FILTRCATEGOR & XLT_FILTRNIVEL
'=====================================================================================================================
    subQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico

''=====================================================================================================================
'    'PERIODO
'    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
'        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/yy") & _
'                            " a " & Format(DtpFim.Value, "dd/MM/yy")
'        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".enma_dt_Entrada >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
'                           " AND  " & XLT_CONSULTA & ".enma_dt_Entrada <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
'
'    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
'        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/MM/YY")
'        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".enma_dt_Entrada >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"
'
'    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
'        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/MM/YY")
'        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".enma_dt_Entrada <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"
'
'    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
'        XLT_TEXTOPERIODO = "Período: Geral"
'        XLT_FILTRPERIODO = ""
'    End If
'
''=====================================================================================================================
'    'NATUREZA
'    XLT_FILTRNATUREZ = ""
'    If ChkNormal.Value = 1 Then
'        XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('1'"
'        XLT_TEXTONATUREZ = "Normal"
'    End If
'    If ChkDoado.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('2'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'2'"
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Doado"
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Doado"
'        End If
'    End If
'    If ChkConsignado.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('3'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'3'"
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Consignado"
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Consignado"
'        End If
'    End If
'    If ChkDevolucao.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('4'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'4'"
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Devolução C.C."
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Devolução C.C."
'        End If
'    End If
'    If ChkTransferencia.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('5'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'5'"
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Transferência"
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Transferência"
'        End If
'    End If
'    If ChkApl.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('6'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'6' "
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Aplicação Direta"
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Aplicação Direta"
'        End If
'    End If
'    If ChkInventario.Value = 1 Then
'        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('0'"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'0'"
'        End If
'        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
'            XLT_TEXTONATUREZ = "Ajute Inventário"
'        Else
'            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", Ajuste Inventário"
'        End If
'    End If
'    XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ")) "
'    If ChkNormal.Value = 1 And _
'        ChkDoado.Value = 1 And _
'        ChkConsignado.Value = 1 And _
'        ChkDevolucao.Value = 1 And _
'        ChkTransferencia.Value = 1 And _
'        ChkApl.Value = 1 And _
'        ChkInventario.Value = 1 Then
'        XLT_TEXTONATUREZ = "Geral"
'    End If
'
''=====================================================================================================================
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".cere_cd_PcrEntrada = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
    Else
        XLT_FILTRALMOXAR = ""
        XLT_TEXTOALMOXAR = "Almoxarifado: Geral"
    End If

''=====================================================================================================================
'    'Material
'    If CboMaterial.BoundText <> "" Then
'        XLT_FILTRMATERIA = "AND (" & XLT_CONSULTA & ".mate_cd_Reduzido=" & DatMateriais.Recordset.Fields("mate_cd_Reduzido") & ")"
'        XLT_TEXTOMATERIA = "Material: " & CboMaterial.Text
'    Else
'        XLT_FILTRMATERIA = ""
'        XLT_TEXTOMATERIA = "Material: Geral"
'    End If
'
''=====================================================================================================================
'    Screen.MousePointer = vbHourglass
'
'    'abre query relatorio
'    XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRNATUREZ & XLT_FILTRALMOXAR & XLT_FILTRCATEGOR & _
'              XLT_FILTRMATERIA
'
'    'NOME DO MATERIAL
'    If OptBasico.Value = True Then
'        XGT_SQL = XGT_SQL & " ORDER BY enma_cd_NaturezaDocumento, cate_cd_Estruturado, enma_dt_Entrada, mate_tx_NomeBase"
'    Else
'        XGT_SQL = XGT_SQL & " ORDER BY enma_cd_NaturezaDocumento, cate_cd_Estruturado, enma_dt_Entrada, mate_tx_NomeGenerico"
'    End If
'
'    If XGO_QUERYREL.RecordCount = 0 Then
'        Screen.MousePointer = vbDefault
'        MsgBox "Não Existem Registros com os Filtros Selecionados", vbCritical + vbApplicationModal, "ATENÇÃO"
'        Exit Sub
'    End If

'=====================================================================================================================
    'carrega sub relatorios
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    subQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico

    If FunTipoMoeda() = "D" Then
        XGT_SQL = "SELECT * FROM ConsESTRelEntrAnaliticoDia WHERE empr_cd_Empresa = " & PCodEmpresa
    Else
        XGT_SQL = "SELECT * FROM ConsESTRelEntrAnaliticoMes WHERE empr_cd_Empresa = " & PCodEmpresa
    End If
    subQOpenRecordset XGO_QUERYENT, XGT_SQL, Estatico
    
'=====================================================================================================================
    'ESCONDE ESTE FORMULARIO
    FrmRelEntrCategoria.Hide

'=====================================================================================================================
    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Relação de Entrada de Materiais - Resumo Por Categoria"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelEntrResumoCat.rpt")
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1

''=====================================================================================================================
    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)

    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)

'    'Natureza
'    XGR_RELATORIO.FormulaFields.GetItemByName("Naturezas").Text = Chr(34) & "Natureza: " & XLT_TEXTONATUREZ & Chr(34)
'
    'Almoxarifado
    XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)

'    'Categoria
'    XGR_RELATORIO.FormulaFields.GetItemByName("Categoria").Text = Chr(34) & XLT_TEXTOCATEGOR & Chr(34)
'
'    'nome do material
'    If OptBasico.Value = True Then
'        XGR_RELATORIO.FormulaFields.GetItemByName("TipoDescMat").Text = Chr(34) & "B" & Chr(34)
'    Else
'        XGR_RELATORIO.FormulaFields.GetItemByName("TipoDescMat").Text = Chr(34) & "G" & Chr(34)
'    End If
'
''=====================================================================================================================
    'Valor Indexado
    If OptIndexSim.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores Indexados" & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If

''=====================================================================================================================
    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYENT, "ConsESTRelEntrAnalitico"

'=====================================================================================================================
    'APRESENTA relatorio principal
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""

'=====================================================================================================================
    Unload Me
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub

Private Sub cmdLimpaNivel_Click()
    CboNivel.BoundText = ""
End Sub

Private Sub CmdLimpCategoria_Click()
    CboCategoria.BoundText = ""
End Sub
Private Sub Form_Activate()
    Set Formulario = FrmRelEntrCategoria
End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelEntrCategoria
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S'"
    subConectarControleDados DatAlmoxarifado, XGT_SQL, Estatico
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'carrega categorias
    XGT_SQL = "SELECT * FROM ConsGENCatCombo ORDER BY cate_cd_Estruturado"
    subConectarControleDados DatCategoria, XGT_SQL, Estatico
    CboCategoria.BoundText = ""
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
    
    'Carrega Niveis
    XGT_SQL = "SELECT DISTINCT cate_cd_UltNivel FROM Categorias ORDER BY cate_cd_UltNivel"
    subConectarControleDados DatNivel, XGT_SQL, Estatico
    
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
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


