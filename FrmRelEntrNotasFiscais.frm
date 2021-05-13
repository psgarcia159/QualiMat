VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelEntrNotasFiscais 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório de Notas Fiscais Recebidas"
   ClientHeight    =   3300
   ClientLeft      =   525
   ClientTop       =   2040
   ClientWidth     =   8865
   Icon            =   "FrmRelEntrNotasFiscais.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   8865
   StartUpPosition =   2  'CenterScreen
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
      Left            =   7320
      TabIndex        =   16
      Top             =   2880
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
      Left            =   5640
      TabIndex        =   15
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   2775
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   8655
      Begin VB.Frame FraNatureza 
         Caption         =   " Natureza da Operação "
         ForeColor       =   &H00000000&
         Height          =   1560
         Left            =   120
         TabIndex        =   23
         Top             =   1150
         Width           =   3675
         Begin VB.CheckBox ChkFrete 
            Caption         =   "Frete FOB"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   29
            Top             =   1200
            Width           =   2055
         End
         Begin VB.CheckBox ChkNormal 
            Caption         =   "Compra"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   28
            Top             =   200
            Width           =   2055
         End
         Begin VB.CheckBox ChkDoado 
            Caption         =   "Doação"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   27
            Top             =   450
            Width           =   2055
         End
         Begin VB.CheckBox ChkConsignado 
            Caption         =   "Consignação - Remessa"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   26
            Top             =   700
            Width           =   2055
         End
         Begin VB.CommandButton CmdTodasNaturezas 
            Caption         =   "&Todas"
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
            Left            =   2640
            TabIndex        =   25
            Top             =   1080
            Width           =   855
         End
         Begin VB.CheckBox ChkFatura 
            Caption         =   "Consignação - Fatura"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   24
            Top             =   950
            Width           =   2055
         End
      End
      Begin VB.Frame FraApresentaTotal 
         Caption         =   " Apresenta Sub Total "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   6660
         TabIndex        =   20
         Top             =   1755
         Width           =   1815
         Begin VB.OptionButton OptSubTotalNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   960
            TabIndex        =   22
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptSubTotalSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   21
            Top             =   200
            Width           =   735
         End
      End
      Begin VB.Frame FraValores 
         Caption         =   " Valores Indexados "
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   4020
         TabIndex        =   17
         Top             =   1755
         Visible         =   0   'False
         Width           =   1815
         Begin VB.OptionButton OptIndexNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   960
            TabIndex        =   19
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptIndexSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   18
            Top             =   200
            Width           =   735
         End
      End
      Begin Threed.SSPanel PanOrigem 
         Height          =   470
         Left            =   120
         TabIndex        =   6
         Top             =   670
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
         Begin Threed.SSCommand CmdLimpaFornecedor 
            Height          =   315
            Left            =   7800
            TabIndex        =   9
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelEntrNotasFiscais.frx":2AFA
            Picture         =   "FrmRelEntrNotasFiscais.frx":2F4C
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmRelEntrNotasFiscais.frx":305E
            Height          =   315
            Left            =   1200
            TabIndex        =   8
            Top             =   80
            Width           =   6495
            _ExtentX        =   11456
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_Fantasia"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin VB.Label LblFornecedor 
            Alignment       =   1  'Right Justify
            Caption         =   "Fornecedor:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   140
            Width           =   945
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   600
         Left            =   4020
         TabIndex        =   10
         Top             =   1150
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   12
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   15794177
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   14
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   15794177
            CurrentDate     =   37426
         End
         Begin VB.Label LblInicio 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   11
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
            TabIndex        =   13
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
            MouseIcon       =   "FrmRelEntrNotasFiscais.frx":307A
            Picture         =   "FrmRelEntrNotasFiscais.frx":34CC
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelEntrNotasFiscais.frx":35DE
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
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   240
      Top             =   4440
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
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   2640
      Top             =   4440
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
End
Attribute VB_Name = "FrmRelEntrNotasFiscais"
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

Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
    End If
End Sub


Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    'variaveis
    Dim XLT_CONSULTA        As String
    
    Dim XLT_TEXTONATUREZ    As String
    Dim XLT_FILTRNATUREZ    As String
    
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String

    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String

    Dim XLT_TEXTOFORCROR    As String
    Dim XLT_FILTRFORCROR    As String
    
    Dim XLO_MOEDA           As ADODB.Recordset
    Dim XLL_CODMOEDA        As Integer
    If ChkNormal.Value = 0 And _
       ChkDoado.Value = 0 And _
       ChkConsignado.Value = 0 And _
       ChkFatura.Value = 0 And _
       ChkFrete.Value = 0 Then
        MsgBox "Selecione pelo menos uma Natureza de Operação", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If
    
    'SELECIONA A CONSULTA
'    If FunTipoMoeda() = "D" Then
    XLT_CONSULTA = "consESTRelEntrNotasFiscaisSM"
    XLL_CODMOEDA = 1
    

'    SELECIONA MOEDA PADRAO
    
'    XGT_SQL = "SELECT * FROM Moedas WHERE moed_tx_padrao='s'"
'    SubQOpenRecordset XLO_MOEDA, XGT_SQL, Estatico
'    If Not XLO_MOEDA.EOF Then
'      XLL_CODMOEDA = XLO_MOEDA!moed_cd_CodMoeda
'      If XLO_MOEDA("moed_tx_Indexacao") = "M" Then
'        XLT_CONSULTA = "consESTRelEntrNotasFiscaisMes"
'      End If
'    End If
'
'    XLO_MOEDA.Close
    
    'CONSTRUÇÃO DA QUERY
    
    XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE (" & XLT_CONSULTA & ".empr_cd_Empresa=" & PCodEmpresa & ")" '& " and (" & XLT_CONSULTA & ".moed_cd_CodMoeda = " & XLL_CODMOEDA & ")"
    
    'PERIODO
    XLT_FILTRPERIODO = ""
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/YY") & _
                            " a " & Format(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".Data <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/mm/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Data<= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""

    End If
        
    'NATUREZA
    XLT_FILTRNATUREZ = ""
    If ChkNormal.Value = 1 Then
        'XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('1'"
        XLT_FILTRNATUREZ = " AND (" & XLT_CONSULTA & ".NatOperacao IN ('1'"
        XLT_TEXTONATUREZ = ChkNormal.Caption
    End If
    
    If ChkDoado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            'XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('2'"
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".NatOperacao IN ('2'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'2'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkDoado.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkDoado.Caption
        End If
    End If
    
    If ChkConsignado.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            'XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('3'"
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".NatOperacao IN ('3'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'3'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkConsignado.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkConsignado.Caption
        End If
    End If
    
    If ChkFatura.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            'XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('7'"
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".NatOperacao IN ('7'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'7'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkFatura.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkFatura.Caption
        End If
    End If
        
    If ChkFrete.Value = 1 Then
        If Len(Trim(XLT_FILTRNATUREZ)) = 0 Then
            'XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".enma_cd_NaturezaDocumento IN ('1'"
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (" & XLT_CONSULTA & ".NatOperacao IN ('1'"
        Else
            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ",'1'"
        End If
        If Len(Trim(XLT_TEXTONATUREZ)) = 0 Then
            XLT_TEXTONATUREZ = ChkFrete.Caption
        Else
            XLT_TEXTONATUREZ = XLT_TEXTONATUREZ & ", " & ChkFrete.Caption
        End If
    End If
            
    XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & ")) "
    
'    If ChkFrete.Value = 1 Then
'        If ChkNormal.Value = 1 Or ChkDoado.Value = 1 Or ChkConsignado.Value = 1 Or ChkFatura.Value = 1 Then
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (TipoNota='F' OR TipoNota='E')"
'        Else
'            XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (TipoNota='F')"
'        End If
'    Else
'        XLT_FILTRNATUREZ = XLT_FILTRNATUREZ & " AND (TipoNota='E')"
'    End If
    
    If ChkNormal.Value = 1 And _
        ChkDoado.Value = 1 And _
        ChkConsignado.Value = 1 And _
        ChkFatura.Value = 1 And _
        ChkFrete.Value = 1 Then
        XLT_TEXTONATUREZ = "Geral"
    End If
        
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
        'XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".cere_cd_PcrEntrada = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
        XLT_FILTRALMOXAR = " AND " & XLT_CONSULTA & ".CodPcrDestino= '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "'"
    Else
        XLT_TEXTOALMOXAR = ""
        XLT_FILTRALMOXAR = ""
    End If
    
    'FORNECEDOR/CRORIGEM
    If CboFornecedor.BoundText <> "" Then
        XLT_FILTRFORCROR = " AND (" & XLT_CONSULTA & ".focl_cd_FornCli=" & DatFornecedor.Recordset.Fields("focl_cd_FornCli") & ")"
        XLT_TEXTOFORCROR = "Fornecedor: " & CboFornecedor.Text
    Else
        XLT_FILTRFORCROR = ""
        XLT_TEXTOFORCROR = "Fornecedor: Geral"
    End If
    
    Screen.MousePointer = vbHourglass

    'CRIA query relatorio
    XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRALMOXAR & XLT_FILTRFORCROR & XLT_FILTRNATUREZ & "order by Data, Fornecedor, NotasFiscais"

    'abre query
    SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico

    If XGO_QUERYREL.RecordCount = 0 Then
        Screen.MousePointer = vbDefault
        MsgBox "Não Existem Registros com os Filtros Selecionados", vbCritical + vbApplicationModal, "ATENÇÃO"
        Exit Sub
    End If
    
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico
    
    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Relatório de Notas Fiscais Recebidas"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelEntrNotasFiscais.rpt", 1)
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1
    
    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)

    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)

    'Almoxarifado
    If FunNulo(XLT_TEXTOALMOXAR) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)
    End If

    'Fornecedor/C.C.Orgiem
    XGR_RELATORIO.FormulaFields.GetItemByName("Fornecedor").Text = Chr(34) & XLT_TEXTOFORCROR & Chr(34)
    
    'Natureza
    XGR_RELATORIO.FormulaFields.GetItemByName("Natureza").Text = Chr(34) & XLT_TEXTONATUREZ & Chr(34)
    'Valor Indexado
    If OptIndexSim.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & funNomeMoeda() & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If
    
    'subtotal
    If OptSubTotalSim.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "S" & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("SubTotal_SimNao").Text = Chr(34) & "N" & Chr(34)
    End If
    
    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    
    'apresenta relatorio
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
End Sub

Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub

Private Sub CmdLimpaFornecedor_Click()
    CboFornecedor.BoundText = ""
End Sub

Private Sub CmdTodasNaturezas_Click()
    If ChkNormal.Enabled Then
        ChkNormal.Value = 1
    End If
    If ChkDoado.Enabled Then
        ChkDoado.Value = 1
    End If
    If ChkConsignado.Enabled Then
        ChkConsignado.Value = 1
    End If
    If ChkFatura.Enabled Then
        ChkFatura.Value = 1
    End If
    If ChkFrete.Enabled Then
        ChkFrete.Value = 1
    End If
End Sub

Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    Set Formulario = FrmRelEntrNotasFiscais
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelEntrNotasFiscais
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    
    'PEGA O ALMOXARIFADO CENTRAL
    DatAlmoxarifado.Recordset.Filter = "cere_bl_AlmoxCentral='S'"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_estruturado
    DatAlmoxarifado.Recordset.Filter = ""
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'carrega Fornecedor
    XGT_SQL = "SELECT DISTINCT F.* FROM FornClientes F " & _
              "WHERE F.focl_tx_Classe = 'F' AND " & _
              "      (F.focl_tx_Tipo = '3' or F.focl_tx_Tipo = 'J')" & _
              " ORDER BY focl_tx_Fantasia"
    subConectarControleDadosNV DatFornecedor, XGT_SQL, Estatico
    CboFornecedor.BoundText = ""
    
    'data
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
End Sub
Private Sub MskAlmoxarifado_GotFocus()
    subSelecionaMSK MskAlmoxarifado
End Sub
Private Sub MskAlmoxarifado_LostFocus()
    'MskAlmoxarifado.PromptInclude = False
    If Len(Trim(MskAlmoxarifado.Text)) <> 0 Then
        'MskAlmoxarifado.Text = Format(MskAlmoxarifado.Text, Replace(pPCRmascara, "9", "0"))
        'MskAlmoxarifado.PromptInclude = True
        CboAlmoxarifado.BoundText = MskAlmoxarifado.Text
        If CboAlmoxarifado.Text = "" Then
            MsgBox "Não existe Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskAlmoxarifado.PromptInclude = True
End Sub







