VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaMateriais 
   Caption         =   "Tabela de Materiais"
   ClientHeight    =   4545
   ClientLeft      =   1800
   ClientTop       =   2805
   ClientWidth     =   10215
   Icon            =   "TelaMateriais.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   10215
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanInventario 
      Height          =   3855
      Left            =   720
      TabIndex        =   14
      Top             =   1080
      Width           =   8775
      _Version        =   65536
      _ExtentX        =   15478
      _ExtentY        =   6800
      _StockProps     =   15
      Caption         =   "Inventário"
      ForeColor       =   12582912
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
      BevelInner      =   1
      Alignment       =   6
      Begin VB.CommandButton CmdSelecionaTodosInvent 
         Caption         =   "Seleciona Todos"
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
         Left            =   2520
         TabIndex        =   19
         Top             =   3360
         Width           =   1620
      End
      Begin VB.CommandButton CmdDesmarcaTodosInvent 
         Caption         =   "Desmarca Todos"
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
         Left            =   4320
         TabIndex        =   18
         Top             =   3360
         Width           =   1620
      End
      Begin VB.CommandButton CmdGravarInventario 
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
         Left            =   6120
         TabIndex        =   17
         Top             =   3360
         Width           =   1020
      End
      Begin VB.CommandButton CmdCancelarInventario 
         Caption         =   "Sair"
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
         Left            =   7320
         TabIndex        =   16
         Top             =   3360
         Width           =   1020
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGridInventario 
         Height          =   2715
         Left            =   360
         TabIndex        =   15
         Top             =   480
         Width           =   7995
         _ExtentX        =   14102
         _ExtentY        =   4789
         _LayoutType     =   4
         _RowHeight      =   22
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código Estoque"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Código Reduzido"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "FormatText Event"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Material"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   80
         Columns(3)._MaxComboItems=   5
         Columns(3).ValueItems(0)._DefaultItem=   0
         Columns(3).ValueItems(0).Value=   "N"
         Columns(3).ValueItems(0).Value.vt=   8
         Columns(3).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(3).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(3).ValueItems(0).DisplayValue(1)=   "AAAAAAD8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8"
         Columns(3).ValueItems(0).DisplayValue(2)=   "/vwAAPz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+"
         Columns(3).ValueItems(0).DisplayValue(3)=   "/AAA/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78"
         Columns(3).ValueItems(0).DisplayValue(4)=   "AAD8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwA"
         Columns(3).ValueItems(0).DisplayValue(5)=   "APz+/Pz+/Pz+/ISChISChISChISChISChISChISChISChISChISChISChPz+/Pz+/Pz+/Pz+/AAA"
         Columns(3).ValueItems(0).DisplayValue(6)=   "/P78/P78/P78hIKE/P78/P78/P78/P78/P78/P78/P78/P78/P78hIKE/P78/P78/P78/P78AAD8"
         Columns(3).ValueItems(0).DisplayValue(7)=   "/vz8/vz8/vyEgoT8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vyEgoT8/vz8/vz8/vz8/vwAAPz+"
         Columns(3).ValueItems(0).DisplayValue(8)=   "/Pz+/Pz+/ISChPz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/ISChPz+/Pz+/Pz+/Pz+/AAA/P78"
         Columns(3).ValueItems(0).DisplayValue(9)=   "/P78/P78hIKE/P78/P78/P78/P78/P78/P78/P78/P78/P78hIKE/P78/P78/P78/P78AAD8/vz8"
         Columns(3).ValueItems(0).DisplayValue(10)=   "/vz8/vyEgoT8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vyEgoT8/vz8/vz8/vz8/vwAAPz+/Pz+"
         Columns(3).ValueItems(0).DisplayValue(11)=   "/Pz+/ISChPz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/ISChPz+/Pz+/Pz+/Pz+/AAA/P78/P78"
         Columns(3).ValueItems(0).DisplayValue(12)=   "/P78hIKE/P78/P78/P78/P78/P78/P78/P78/P78/P78hIKE/P78/P78/P78/P78AAD8/vz8/vz8"
         Columns(3).ValueItems(0).DisplayValue(13)=   "/vyEgoT8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vyEgoT8/vz8/vz8/vz8/vwAAPz+/Pz+/Pz+"
         Columns(3).ValueItems(0).DisplayValue(14)=   "/ISChPz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/ISChPz+/Pz+/Pz+/Pz+/AAA/P78/P78/P78"
         Columns(3).ValueItems(0).DisplayValue(15)=   "hIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKE/P78/P78/P78/P78AAD8/vz8/vz8/vz8"
         Columns(3).ValueItems(0).DisplayValue(16)=   "/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwAAPz+/Pz+/Pz+/Pz+"
         Columns(3).ValueItems(0).DisplayValue(17)=   "/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/AAA/P78/P78/P78/P78"
         Columns(3).ValueItems(0).DisplayValue(18)=   "/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78AAA="
         Columns(3).ValueItems(0).DisplayValue.vt=   9
         Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems(1)._DefaultItem=   0
         Columns(3).ValueItems(1).Value=   "S"
         Columns(3).ValueItems(1).Value.vt=   8
         Columns(3).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(3).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
         Columns(3).ValueItems(1).DisplayValue(1)=   "AAAAAAD8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwA"
         Columns(3).ValueItems(1).DisplayValue(2)=   "/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78APz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(3)=   "/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/AD8/vz8/vz8/vz8"
         Columns(3).ValueItems(1).DisplayValue(4)=   "/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwA/P78/P78/P78hIKEhIKE"
         Columns(3).ValueItems(1).DisplayValue(5)=   "hIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKEhIKE/P78/P78/P78APz+/Pz+/Pz+/ISChPz+/Pz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(6)=   "/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/ISChPz+/Pz+/Pz+/AD8/vz8/vz8/vyEgoT8/vz8/vz8/vwEAgT8"
         Columns(3).ValueItems(1).DisplayValue(7)=   "/vz8/vz8/vz8/vz8/vyEgoT8/vz8/vz8/vwA/P78/P78/P78hIKE/P78/P78BAIEBAIEBAIE/P78"
         Columns(3).ValueItems(1).DisplayValue(8)=   "/P78/P78/P78hIKE/P78/P78/P78APz+/Pz+/Pz+/ISChPz+/AQCBAQCBAQCBAQCBAQCBPz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(9)=   "/Pz+/ISChPz+/Pz+/Pz+/AD8/vz8/vz8/vyEgoT8/vwEAgQEAgT8/vwEAgQEAgQEAgT8/vz8/vyE"
         Columns(3).ValueItems(1).DisplayValue(10)=   "goT8/vz8/vz8/vwA/P78/P78/P78hIKE/P78BAIE/P78/P78/P78BAIEBAIEBAIE/P78hIKE/P78"
         Columns(3).ValueItems(1).DisplayValue(11)=   "/P78/P78APz+/Pz+/Pz+/ISChPz+/Pz+/Pz+/Pz+/Pz+/Pz+/AQCBAQCBPz+/ISChPz+/Pz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(12)=   "/AD8/vz8/vz8/vyEgoT8/vz8/vz8/vz8/vz8/vz8/vz8/vwEAgT8/vyEgoT8/vz8/vz8/vwA/P78"
         Columns(3).ValueItems(1).DisplayValue(13)=   "/P78/P78hIKE/P78/P78/P78/P78/P78/P78/P78/P78/P78hIKE/P78/P78/P78APz+/Pz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(14)=   "/ISChISChISChISChISChISChISChISChISChISChISChPz+/Pz+/Pz+/AD8/vz8/vz8/vz8/vz8"
         Columns(3).ValueItems(1).DisplayValue(15)=   "/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwA/P78/P78/P78/P78/P78/P78"
         Columns(3).ValueItems(1).DisplayValue(16)=   "/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78/P78APz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+"
         Columns(3).ValueItems(1).DisplayValue(17)=   "/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/Pz+/AD8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vz8"
         Columns(3).ValueItems(1).DisplayValue(18)=   "/vz8/vz8/vz8/vz8/vz8/vz8/vz8/vwA"
         Columns(3).ValueItems(1).DisplayValue.vt=   9
         Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(3).ValueItems.Count=   2
         Columns(3).Caption=   "Inventario"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   4
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).Size  =   389
         Splits(0).Size.vt=   2
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColMove=   -1  'True
         Splits(0).FetchRowStyle=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=4"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2117"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2037"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=516"
         Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(7)=   "Column(1).Width=5583"
         Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=5503"
         Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(11)=   "Column(1).AllowSizing=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=516"
         Splits(0)._ColumnProps(13)=   "Column(1).Visible=0"
         Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=9869"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=9790"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2).AllowSizing=0"
         Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=512"
         Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(25)=   "Column(3).Width=79"
         Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=513"
         Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         Appearance      =   0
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
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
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
         _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.alignment=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6,.namedParent=38"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=50,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=13,.wraptext=-1"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13,.alignment=0"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=110,.parent=13,.alignment=2"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=107,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=108,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=109,.parent=17"
         _StyleDefs(52)  =   "Named:id=33:Normal"
         _StyleDefs(53)  =   ":id=33,.parent=0"
         _StyleDefs(54)  =   "Named:id=34:Heading"
         _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(56)  =   ":id=34,.wraptext=-1"
         _StyleDefs(57)  =   "Named:id=35:Footing"
         _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(59)  =   "Named:id=36:Selected"
         _StyleDefs(60)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(61)  =   "Named:id=37:Caption"
         _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(63)  =   "Named:id=38:HighlightRow"
         _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(65)  =   "Named:id=39:EvenRow"
         _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(67)  =   "Named:id=40:OddRow"
         _StyleDefs(68)  =   ":id=40,.parent=33"
         _StyleDefs(69)  =   "Named:id=41:RecordSelector"
         _StyleDefs(70)  =   ":id=41,.parent=34"
         _StyleDefs(71)  =   "Named:id=42:FilterBar"
         _StyleDefs(72)  =   ":id=42,.parent=33"
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaMateriais.frx":27A2
      Height          =   2955
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   5212
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código Reduzido"
      Columns(0).DataField=   "CodigoReduzido"
      Columns(0).NumberFormat=   "FormatText Event"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Material"
      Columns(1).DataField=   "mate_tx_NomeBase"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Un. Contr."
      Columns(2).DataField=   "UnPadrao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Un. Forn."
      Columns(3).DataField=   "unFornecimento"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Código Estoque"
      Columns(4).DataField=   "CodEstoque"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "% IPI"
      Columns(5).DataField=   "PercIpi"
      Columns(5).NumberFormat=   "Percent"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Classe ABC"
      Columns(6).DataField=   "cabc_cd_Classe"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   80
      Columns(7)._MaxComboItems=   5
      Columns(7).ValueItems(0)._DefaultItem=   0
      Columns(7).ValueItems(0).Value=   "N"
      Columns(7).ValueItems(0).Value.vt=   8
      Columns(7).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(7).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(7).ValueItems(0).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(7).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(7).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(7).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(7).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(7).ValueItems(0).DisplayValue.vt=   9
      Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems(1)._DefaultItem=   0
      Columns(7).ValueItems(1).Value=   "S"
      Columns(7).ValueItems(1).Value.vt=   8
      Columns(7).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(7).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(7).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(7).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(7).ValueItems(1).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(7).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(7).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(7).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(7).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(7).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(7).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(7).ValueItems(1).DisplayValue.vt=   9
      Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(7).ValueItems.Count=   2
      Columns(7).Caption=   "Invent."
      Columns(7).DataField=   "slma_bl_inventario"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Estoque Minimo"
      Columns(8).DataField=   "slma_vl_EstoqueMinimo"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Estoque Maximo"
      Columns(9).DataField=   "slma_vl_EstoqueMaximo"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Ponto Ressup."
      Columns(10).DataField=   "slma_vl_PontoReposicao"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "S. Atual Comprado"
      Columns(11).DataField=   "slma_vl_SaldoNormal"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "S. Atual Doado"
      Columns(12).DataField=   "slma_vl_SaldoDoacao"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "S. Atual Consignado"
      Columns(13).DataField=   "slma_vl_SaldoConsignacao"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Custo Medio Nacional"
      Columns(14).DataField=   "slma_vl_CustoMedioNacional"
      Columns(14).NumberFormat=   "###,##0.###0"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Custo Médio Indexado"
      Columns(15).DataField=   "slma_vl_CustoMedioIndexado"
      Columns(15).NumberFormat=   "###,##0.###0"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "Requisito Legal"
      Columns(16).DataField=   "RequisitoLegal"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "Passível de Contrato"
      Columns(17).DataField=   "PassivelContrato"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Valor de Referência"
      Columns(18).DataField=   "mate_vl_ValorReferencia"
      Columns(18).NumberFormat=   "Standard"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Ramo de Atividade"
      Columns(19).DataField=   "raat_tx_Descricao"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "Serviço Especializado"
      Columns(20).DataField=   "ServicoEspecializado"
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "E-mail Alerta"
      Columns(21).DataField=   "mate_tx_EmailAlerta"
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   22
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).SizeMode=   2
      Splits(0).Size  =   2
      Splits(0).Size.vt=   2
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=22"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1640"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1561"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0).AllowSizing=0"
      Splits(0)._ColumnProps(6)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=8996"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=8916"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1).AllowSizing=0"
      Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=512"
      Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=1535"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1455"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2).AllowSizing=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=513"
      Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=1349"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=1270"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3).AllowSizing=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=513"
      Splits(0)._ColumnProps(31)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(32)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4).AllowSizing=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=513"
      Splits(0)._ColumnProps(39)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(41)=   "Column(5).Width=1244"
      Splits(0)._ColumnProps(42)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._WidthInPix=1164"
      Splits(0)._ColumnProps(44)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(45)=   "Column(5).AllowSizing=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(47)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(48)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(49)=   "Column(6).Width=1244"
      Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=1164"
      Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(53)=   "Column(6).AllowSizing=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=513"
      Splits(0)._ColumnProps(55)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(56)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(57)=   "Column(6)._MinWidth=89068304"
      Splits(0)._ColumnProps(58)=   "Column(7).Width=1323"
      Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=1244"
      Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(7).AllowSizing=0"
      Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=513"
      Splits(0)._ColumnProps(64)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(66)=   "Column(8).Width=2699"
      Splits(0)._ColumnProps(67)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(8)._WidthInPix=2619"
      Splits(0)._ColumnProps(69)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(8).AllowSizing=0"
      Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=514"
      Splits(0)._ColumnProps(72)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(74)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(75)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(76)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(77)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(78)=   "Column(9).AllowSizing=0"
      Splits(0)._ColumnProps(79)=   "Column(9)._ColStyle=514"
      Splits(0)._ColumnProps(80)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(81)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(82)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(83)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(84)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(85)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(86)=   "Column(10).AllowSizing=0"
      Splits(0)._ColumnProps(87)=   "Column(10)._ColStyle=514"
      Splits(0)._ColumnProps(88)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(89)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(90)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(91)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(92)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(93)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(94)=   "Column(11).AllowSizing=0"
      Splits(0)._ColumnProps(95)=   "Column(11)._ColStyle=514"
      Splits(0)._ColumnProps(96)=   "Column(11).AllowFocus=0"
      Splits(0)._ColumnProps(97)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(98)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(99)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(100)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(101)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(102)=   "Column(12).AllowSizing=0"
      Splits(0)._ColumnProps(103)=   "Column(12)._ColStyle=514"
      Splits(0)._ColumnProps(104)=   "Column(12).AllowFocus=0"
      Splits(0)._ColumnProps(105)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(106)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(107)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(108)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(109)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(110)=   "Column(13).AllowSizing=0"
      Splits(0)._ColumnProps(111)=   "Column(13)._ColStyle=514"
      Splits(0)._ColumnProps(112)=   "Column(13).AllowFocus=0"
      Splits(0)._ColumnProps(113)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(114)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(115)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(116)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(117)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(118)=   "Column(14).AllowSizing=0"
      Splits(0)._ColumnProps(119)=   "Column(14)._ColStyle=514"
      Splits(0)._ColumnProps(120)=   "Column(14).AllowFocus=0"
      Splits(0)._ColumnProps(121)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(122)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(123)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(124)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(125)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(126)=   "Column(15).AllowSizing=0"
      Splits(0)._ColumnProps(127)=   "Column(15)._ColStyle=514"
      Splits(0)._ColumnProps(128)=   "Column(15).AllowFocus=0"
      Splits(0)._ColumnProps(129)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(130)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(131)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(132)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(133)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(134)=   "Column(16)._ColStyle=516"
      Splits(0)._ColumnProps(135)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(136)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(137)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(138)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(139)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(140)=   "Column(17)._ColStyle=516"
      Splits(0)._ColumnProps(141)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(142)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(143)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(144)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(145)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(146)=   "Column(18)._ColStyle=516"
      Splits(0)._ColumnProps(147)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(148)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(149)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(150)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(151)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(152)=   "Column(19)._ColStyle=516"
      Splits(0)._ColumnProps(153)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(154)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(155)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(156)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(157)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(158)=   "Column(20)._ColStyle=516"
      Splits(0)._ColumnProps(159)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(160)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(161)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(162)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(163)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(164)=   "Column(21)._ColStyle=516"
      Splits(0)._ColumnProps(165)=   "Column(21).Order=22"
      Splits(1)._UserFlags=   0
      Splits(1).ExtendRightColumn=   -1  'True
      Splits(1).MarqueeStyle=   3
      Splits(1).Size  =   389
      Splits(1).Size.vt=   2
      Splits(1).RecordSelectors=   0   'False
      Splits(1).RecordSelectorWidth=   503
      Splits(1)._SavedRecordSelectors=   0   'False
      Splits(1).AllowColMove=   -1  'True
      Splits(1).FetchRowStyle=   -1  'True
      Splits(1).DividerColor=   12632256
      Splits(1).SpringMode=   0   'False
      Splits(1)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(1)._ColumnProps(0)=   "Columns.Count=22"
      Splits(1)._ColumnProps(1)=   "Column(0).Width=5583"
      Splits(1)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(1)._ColumnProps(3)=   "Column(0)._WidthInPix=5503"
      Splits(1)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(1)._ColumnProps(5)=   "Column(0).AllowSizing=0"
      Splits(1)._ColumnProps(6)=   "Column(0)._ColStyle=516"
      Splits(1)._ColumnProps(7)=   "Column(0).Visible=0"
      Splits(1)._ColumnProps(8)=   "Column(0).WrapText=1"
      Splits(1)._ColumnProps(9)=   "Column(0).AllowFocus=0"
      Splits(1)._ColumnProps(10)=   "Column(0).Order=1"
      Splits(1)._ColumnProps(11)=   "Column(1).Width=2011"
      Splits(1)._ColumnProps(12)=   "Column(1).DividerColor=0"
      Splits(1)._ColumnProps(13)=   "Column(1)._WidthInPix=1931"
      Splits(1)._ColumnProps(14)=   "Column(1)._EditAlways=0"
      Splits(1)._ColumnProps(15)=   "Column(1).AllowSizing=0"
      Splits(1)._ColumnProps(16)=   "Column(1)._ColStyle=513"
      Splits(1)._ColumnProps(17)=   "Column(1).Visible=0"
      Splits(1)._ColumnProps(18)=   "Column(1).AllowFocus=0"
      Splits(1)._ColumnProps(19)=   "Column(1).Order=2"
      Splits(1)._ColumnProps(20)=   "Column(2).Width=1085"
      Splits(1)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(1)._ColumnProps(22)=   "Column(2)._WidthInPix=1005"
      Splits(1)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(1)._ColumnProps(24)=   "Column(2)._ColStyle=513"
      Splits(1)._ColumnProps(25)=   "Column(2).Order=3"
      Splits(1)._ColumnProps(26)=   "Column(3).Width=926"
      Splits(1)._ColumnProps(27)=   "Column(3).DividerColor=0"
      Splits(1)._ColumnProps(28)=   "Column(3)._WidthInPix=847"
      Splits(1)._ColumnProps(29)=   "Column(3)._EditAlways=0"
      Splits(1)._ColumnProps(30)=   "Column(3)._ColStyle=513"
      Splits(1)._ColumnProps(31)=   "Column(3).Order=4"
      Splits(1)._ColumnProps(32)=   "Column(4).Width=2725"
      Splits(1)._ColumnProps(33)=   "Column(4).DividerColor=0"
      Splits(1)._ColumnProps(34)=   "Column(4)._WidthInPix=2646"
      Splits(1)._ColumnProps(35)=   "Column(4)._EditAlways=0"
      Splits(1)._ColumnProps(36)=   "Column(4)._ColStyle=513"
      Splits(1)._ColumnProps(37)=   "Column(4).Order=5"
      Splits(1)._ColumnProps(38)=   "Column(4)._MinWidth=87701968"
      Splits(1)._ColumnProps(39)=   "Column(5).Width=1032"
      Splits(1)._ColumnProps(40)=   "Column(5).DividerColor=0"
      Splits(1)._ColumnProps(41)=   "Column(5)._WidthInPix=953"
      Splits(1)._ColumnProps(42)=   "Column(5)._EditAlways=0"
      Splits(1)._ColumnProps(43)=   "Column(5)._ColStyle=514"
      Splits(1)._ColumnProps(44)=   "Column(5).Order=14"
      Splits(1)._ColumnProps(45)=   "Column(5)._MinWidth=87699728"
      Splits(1)._ColumnProps(46)=   "Column(6).Width=1508"
      Splits(1)._ColumnProps(47)=   "Column(6).DividerColor=0"
      Splits(1)._ColumnProps(48)=   "Column(6)._WidthInPix=1429"
      Splits(1)._ColumnProps(49)=   "Column(6)._EditAlways=0"
      Splits(1)._ColumnProps(50)=   "Column(6)._ColStyle=513"
      Splits(1)._ColumnProps(51)=   "Column(6).Order=15"
      Splits(1)._ColumnProps(52)=   "Column(7).Width=794"
      Splits(1)._ColumnProps(53)=   "Column(7).DividerColor=0"
      Splits(1)._ColumnProps(54)=   "Column(7)._WidthInPix=714"
      Splits(1)._ColumnProps(55)=   "Column(7)._EditAlways=0"
      Splits(1)._ColumnProps(56)=   "Column(7)._ColStyle=513"
      Splits(1)._ColumnProps(57)=   "Column(7).Order=16"
      Splits(1)._ColumnProps(58)=   "Column(8).Width=1561"
      Splits(1)._ColumnProps(59)=   "Column(8).DividerColor=0"
      Splits(1)._ColumnProps(60)=   "Column(8)._WidthInPix=1482"
      Splits(1)._ColumnProps(61)=   "Column(8)._EditAlways=0"
      Splits(1)._ColumnProps(62)=   "Column(8)._ColStyle=514"
      Splits(1)._ColumnProps(63)=   "Column(8).Order=11"
      Splits(1)._ColumnProps(64)=   "Column(9).Width=1508"
      Splits(1)._ColumnProps(65)=   "Column(9).DividerColor=0"
      Splits(1)._ColumnProps(66)=   "Column(9)._WidthInPix=1429"
      Splits(1)._ColumnProps(67)=   "Column(9)._EditAlways=0"
      Splits(1)._ColumnProps(68)=   "Column(9)._ColStyle=514"
      Splits(1)._ColumnProps(69)=   "Column(9).Order=12"
      Splits(1)._ColumnProps(70)=   "Column(10).Width=1376"
      Splits(1)._ColumnProps(71)=   "Column(10).DividerColor=0"
      Splits(1)._ColumnProps(72)=   "Column(10)._WidthInPix=1296"
      Splits(1)._ColumnProps(73)=   "Column(10)._EditAlways=0"
      Splits(1)._ColumnProps(74)=   "Column(10)._ColStyle=514"
      Splits(1)._ColumnProps(75)=   "Column(10).Order=13"
      Splits(1)._ColumnProps(76)=   "Column(11).Width=1640"
      Splits(1)._ColumnProps(77)=   "Column(11).DividerColor=0"
      Splits(1)._ColumnProps(78)=   "Column(11)._WidthInPix=1561"
      Splits(1)._ColumnProps(79)=   "Column(11)._EditAlways=0"
      Splits(1)._ColumnProps(80)=   "Column(11)._ColStyle=514"
      Splits(1)._ColumnProps(81)=   "Column(11).Order=6"
      Splits(1)._ColumnProps(82)=   "Column(12).Width=1376"
      Splits(1)._ColumnProps(83)=   "Column(12).DividerColor=0"
      Splits(1)._ColumnProps(84)=   "Column(12)._WidthInPix=1296"
      Splits(1)._ColumnProps(85)=   "Column(12)._EditAlways=0"
      Splits(1)._ColumnProps(86)=   "Column(12)._ColStyle=514"
      Splits(1)._ColumnProps(87)=   "Column(12).Order=7"
      Splits(1)._ColumnProps(88)=   "Column(13).Width=1905"
      Splits(1)._ColumnProps(89)=   "Column(13).DividerColor=0"
      Splits(1)._ColumnProps(90)=   "Column(13)._WidthInPix=1826"
      Splits(1)._ColumnProps(91)=   "Column(13)._EditAlways=0"
      Splits(1)._ColumnProps(92)=   "Column(13)._ColStyle=514"
      Splits(1)._ColumnProps(93)=   "Column(13).Order=8"
      Splits(1)._ColumnProps(94)=   "Column(14).Width=2011"
      Splits(1)._ColumnProps(95)=   "Column(14).DividerColor=0"
      Splits(1)._ColumnProps(96)=   "Column(14)._WidthInPix=1931"
      Splits(1)._ColumnProps(97)=   "Column(14)._EditAlways=0"
      Splits(1)._ColumnProps(98)=   "Column(14)._ColStyle=514"
      Splits(1)._ColumnProps(99)=   "Column(14).Order=9"
      Splits(1)._ColumnProps(100)=   "Column(15).Width=2090"
      Splits(1)._ColumnProps(101)=   "Column(15).DividerColor=0"
      Splits(1)._ColumnProps(102)=   "Column(15)._WidthInPix=2011"
      Splits(1)._ColumnProps(103)=   "Column(15)._EditAlways=0"
      Splits(1)._ColumnProps(104)=   "Column(15)._ColStyle=514"
      Splits(1)._ColumnProps(105)=   "Column(15).Order=10"
      Splits(1)._ColumnProps(106)=   "Column(16).Width=1561"
      Splits(1)._ColumnProps(107)=   "Column(16).DividerColor=0"
      Splits(1)._ColumnProps(108)=   "Column(16)._WidthInPix=1482"
      Splits(1)._ColumnProps(109)=   "Column(16)._EditAlways=0"
      Splits(1)._ColumnProps(110)=   "Column(16)._ColStyle=513"
      Splits(1)._ColumnProps(111)=   "Column(16).Order=17"
      Splits(1)._ColumnProps(112)=   "Column(17).Width=1588"
      Splits(1)._ColumnProps(113)=   "Column(17).DividerColor=0"
      Splits(1)._ColumnProps(114)=   "Column(17)._WidthInPix=1508"
      Splits(1)._ColumnProps(115)=   "Column(17)._EditAlways=0"
      Splits(1)._ColumnProps(116)=   "Column(17)._ColStyle=513"
      Splits(1)._ColumnProps(117)=   "Column(17).Order=18"
      Splits(1)._ColumnProps(118)=   "Column(18).Width=1667"
      Splits(1)._ColumnProps(119)=   "Column(18).DividerColor=0"
      Splits(1)._ColumnProps(120)=   "Column(18)._WidthInPix=1588"
      Splits(1)._ColumnProps(121)=   "Column(18)._EditAlways=0"
      Splits(1)._ColumnProps(122)=   "Column(18)._ColStyle=514"
      Splits(1)._ColumnProps(123)=   "Column(18).Order=19"
      Splits(1)._ColumnProps(124)=   "Column(19).Width=2725"
      Splits(1)._ColumnProps(125)=   "Column(19).DividerColor=0"
      Splits(1)._ColumnProps(126)=   "Column(19)._WidthInPix=2646"
      Splits(1)._ColumnProps(127)=   "Column(19)._EditAlways=0"
      Splits(1)._ColumnProps(128)=   "Column(19)._ColStyle=516"
      Splits(1)._ColumnProps(129)=   "Column(19).Order=20"
      Splits(1)._ColumnProps(130)=   "Column(20).Width=2725"
      Splits(1)._ColumnProps(131)=   "Column(20).DividerColor=0"
      Splits(1)._ColumnProps(132)=   "Column(20)._WidthInPix=2646"
      Splits(1)._ColumnProps(133)=   "Column(20)._EditAlways=0"
      Splits(1)._ColumnProps(134)=   "Column(20)._ColStyle=516"
      Splits(1)._ColumnProps(135)=   "Column(20).Order=21"
      Splits(1)._ColumnProps(136)=   "Column(21).Width=2725"
      Splits(1)._ColumnProps(137)=   "Column(21).DividerColor=0"
      Splits(1)._ColumnProps(138)=   "Column(21)._WidthInPix=2646"
      Splits(1)._ColumnProps(139)=   "Column(21)._EditAlways=0"
      Splits(1)._ColumnProps(140)=   "Column(21)._ColStyle=516"
      Splits(1)._ColumnProps(141)=   "Column(21).Order=22"
      Splits.Count    =   2
      PrintInfos(0)._StateFlags=   3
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=62,.parent=87,.alignment=2,.wraptext=-1,.locked=0"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=59,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=60,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=61,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=87,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=70,.parent=87,.alignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=74,.parent=87,.alignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=71,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=72,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=73,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=78,.parent=87,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=75,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=76,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=77,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=82,.parent=87,.alignment=1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=79,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=80,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=81,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=86,.parent=87,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=83,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=84,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=85,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=106,.parent=87,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=103,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=104,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=105,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=114,.parent=87,.alignment=1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=111,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=112,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=113,.parent=91"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=118,.parent=87,.alignment=1"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=115,.parent=88"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=116,.parent=89"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=117,.parent=91"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=122,.parent=87,.alignment=1"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=119,.parent=88"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=120,.parent=89"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=121,.parent=91"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=126,.parent=87,.alignment=1"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=123,.parent=88"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=124,.parent=89"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=125,.parent=91"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=130,.parent=87,.alignment=1"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=127,.parent=88"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=128,.parent=89"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=129,.parent=91"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=134,.parent=87,.alignment=1"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=131,.parent=88"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=132,.parent=89"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=133,.parent=91"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=138,.parent=87,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=135,.parent=88"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=136,.parent=89"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=137,.parent=91"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=142,.parent=87,.alignment=1"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=139,.parent=88"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=140,.parent=89"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=141,.parent=91"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=178,.parent=87"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=175,.parent=88"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=176,.parent=89"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=177,.parent=91"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=186,.parent=87"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=183,.parent=88"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=184,.parent=89"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=185,.parent=91"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=194,.parent=87"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=191,.parent=88"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=192,.parent=89"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=193,.parent=91"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=202,.parent=87"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=199,.parent=88"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=200,.parent=89"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=201,.parent=91"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=210,.parent=87"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=207,.parent=88"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=208,.parent=89"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=209,.parent=91"
      _StyleDefs(120) =   "Splits(0).Columns(21).Style:id=218,.parent=87"
      _StyleDefs(121) =   "Splits(0).Columns(21).HeadingStyle:id=215,.parent=88"
      _StyleDefs(122) =   "Splits(0).Columns(21).FooterStyle:id=216,.parent=89"
      _StyleDefs(123) =   "Splits(0).Columns(21).EditorStyle:id=217,.parent=91"
      _StyleDefs(124) =   "Splits(1).Style:id=13,.parent=1"
      _StyleDefs(125) =   "Splits(1).CaptionStyle:id=22,.parent=4"
      _StyleDefs(126) =   "Splits(1).HeadingStyle:id=14,.parent=2,.alignment=2"
      _StyleDefs(127) =   "Splits(1).FooterStyle:id=15,.parent=3"
      _StyleDefs(128) =   "Splits(1).InactiveStyle:id=16,.parent=5"
      _StyleDefs(129) =   "Splits(1).SelectedStyle:id=18,.parent=6,.namedParent=38"
      _StyleDefs(130) =   "Splits(1).EditorStyle:id=17,.parent=7"
      _StyleDefs(131) =   "Splits(1).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(132) =   "Splits(1).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(133) =   "Splits(1).OddRowStyle:id=21,.parent=10"
      _StyleDefs(134) =   "Splits(1).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(135) =   "Splits(1).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(136) =   "Splits(1).Columns(0).Style:id=28,.parent=13,.wraptext=-1"
      _StyleDefs(137) =   "Splits(1).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(138) =   "Splits(1).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(139) =   "Splits(1).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(140) =   "Splits(1).Columns(1).Style:id=32,.parent=13,.alignment=2"
      _StyleDefs(141) =   "Splits(1).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(142) =   "Splits(1).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(143) =   "Splits(1).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(144) =   "Splits(1).Columns(2).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(145) =   "Splits(1).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(146) =   "Splits(1).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(147) =   "Splits(1).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(148) =   "Splits(1).Columns(3).Style:id=50,.parent=13,.alignment=2"
      _StyleDefs(149) =   "Splits(1).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(150) =   "Splits(1).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(151) =   "Splits(1).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(152) =   "Splits(1).Columns(4).Style:id=54,.parent=13,.alignment=2"
      _StyleDefs(153) =   "Splits(1).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(154) =   "Splits(1).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(155) =   "Splits(1).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(156) =   "Splits(1).Columns(5).Style:id=58,.parent=13,.alignment=1"
      _StyleDefs(157) =   "Splits(1).Columns(5).HeadingStyle:id=55,.parent=14"
      _StyleDefs(158) =   "Splits(1).Columns(5).FooterStyle:id=56,.parent=15"
      _StyleDefs(159) =   "Splits(1).Columns(5).EditorStyle:id=57,.parent=17"
      _StyleDefs(160) =   "Splits(1).Columns(6).Style:id=102,.parent=13,.alignment=2"
      _StyleDefs(161) =   "Splits(1).Columns(6).HeadingStyle:id=99,.parent=14"
      _StyleDefs(162) =   "Splits(1).Columns(6).FooterStyle:id=100,.parent=15"
      _StyleDefs(163) =   "Splits(1).Columns(6).EditorStyle:id=101,.parent=17"
      _StyleDefs(164) =   "Splits(1).Columns(7).Style:id=110,.parent=13,.alignment=2"
      _StyleDefs(165) =   "Splits(1).Columns(7).HeadingStyle:id=107,.parent=14"
      _StyleDefs(166) =   "Splits(1).Columns(7).FooterStyle:id=108,.parent=15"
      _StyleDefs(167) =   "Splits(1).Columns(7).EditorStyle:id=109,.parent=17"
      _StyleDefs(168) =   "Splits(1).Columns(8).Style:id=146,.parent=13,.alignment=1"
      _StyleDefs(169) =   "Splits(1).Columns(8).HeadingStyle:id=143,.parent=14"
      _StyleDefs(170) =   "Splits(1).Columns(8).FooterStyle:id=144,.parent=15"
      _StyleDefs(171) =   "Splits(1).Columns(8).EditorStyle:id=145,.parent=17"
      _StyleDefs(172) =   "Splits(1).Columns(9).Style:id=150,.parent=13,.alignment=1"
      _StyleDefs(173) =   "Splits(1).Columns(9).HeadingStyle:id=147,.parent=14"
      _StyleDefs(174) =   "Splits(1).Columns(9).FooterStyle:id=148,.parent=15"
      _StyleDefs(175) =   "Splits(1).Columns(9).EditorStyle:id=149,.parent=17"
      _StyleDefs(176) =   "Splits(1).Columns(10).Style:id=154,.parent=13,.alignment=1"
      _StyleDefs(177) =   "Splits(1).Columns(10).HeadingStyle:id=151,.parent=14"
      _StyleDefs(178) =   "Splits(1).Columns(10).FooterStyle:id=152,.parent=15"
      _StyleDefs(179) =   "Splits(1).Columns(10).EditorStyle:id=153,.parent=17"
      _StyleDefs(180) =   "Splits(1).Columns(11).Style:id=158,.parent=13,.alignment=1"
      _StyleDefs(181) =   "Splits(1).Columns(11).HeadingStyle:id=155,.parent=14"
      _StyleDefs(182) =   "Splits(1).Columns(11).FooterStyle:id=156,.parent=15"
      _StyleDefs(183) =   "Splits(1).Columns(11).EditorStyle:id=157,.parent=17"
      _StyleDefs(184) =   "Splits(1).Columns(12).Style:id=162,.parent=13,.alignment=1"
      _StyleDefs(185) =   "Splits(1).Columns(12).HeadingStyle:id=159,.parent=14"
      _StyleDefs(186) =   "Splits(1).Columns(12).FooterStyle:id=160,.parent=15"
      _StyleDefs(187) =   "Splits(1).Columns(12).EditorStyle:id=161,.parent=17"
      _StyleDefs(188) =   "Splits(1).Columns(13).Style:id=166,.parent=13,.alignment=1"
      _StyleDefs(189) =   "Splits(1).Columns(13).HeadingStyle:id=163,.parent=14"
      _StyleDefs(190) =   "Splits(1).Columns(13).FooterStyle:id=164,.parent=15"
      _StyleDefs(191) =   "Splits(1).Columns(13).EditorStyle:id=165,.parent=17"
      _StyleDefs(192) =   "Splits(1).Columns(14).Style:id=170,.parent=13,.alignment=1"
      _StyleDefs(193) =   "Splits(1).Columns(14).HeadingStyle:id=167,.parent=14"
      _StyleDefs(194) =   "Splits(1).Columns(14).FooterStyle:id=168,.parent=15"
      _StyleDefs(195) =   "Splits(1).Columns(14).EditorStyle:id=169,.parent=17"
      _StyleDefs(196) =   "Splits(1).Columns(15).Style:id=174,.parent=13,.alignment=1"
      _StyleDefs(197) =   "Splits(1).Columns(15).HeadingStyle:id=171,.parent=14"
      _StyleDefs(198) =   "Splits(1).Columns(15).FooterStyle:id=172,.parent=15"
      _StyleDefs(199) =   "Splits(1).Columns(15).EditorStyle:id=173,.parent=17"
      _StyleDefs(200) =   "Splits(1).Columns(16).Style:id=182,.parent=13,.alignment=2"
      _StyleDefs(201) =   "Splits(1).Columns(16).HeadingStyle:id=179,.parent=14"
      _StyleDefs(202) =   "Splits(1).Columns(16).FooterStyle:id=180,.parent=15"
      _StyleDefs(203) =   "Splits(1).Columns(16).EditorStyle:id=181,.parent=17"
      _StyleDefs(204) =   "Splits(1).Columns(17).Style:id=190,.parent=13,.alignment=2"
      _StyleDefs(205) =   "Splits(1).Columns(17).HeadingStyle:id=187,.parent=14"
      _StyleDefs(206) =   "Splits(1).Columns(17).FooterStyle:id=188,.parent=15"
      _StyleDefs(207) =   "Splits(1).Columns(17).EditorStyle:id=189,.parent=17"
      _StyleDefs(208) =   "Splits(1).Columns(18).Style:id=198,.parent=13,.alignment=1"
      _StyleDefs(209) =   "Splits(1).Columns(18).HeadingStyle:id=195,.parent=14"
      _StyleDefs(210) =   "Splits(1).Columns(18).FooterStyle:id=196,.parent=15"
      _StyleDefs(211) =   "Splits(1).Columns(18).EditorStyle:id=197,.parent=17"
      _StyleDefs(212) =   "Splits(1).Columns(19).Style:id=206,.parent=13"
      _StyleDefs(213) =   "Splits(1).Columns(19).HeadingStyle:id=203,.parent=14"
      _StyleDefs(214) =   "Splits(1).Columns(19).FooterStyle:id=204,.parent=15"
      _StyleDefs(215) =   "Splits(1).Columns(19).EditorStyle:id=205,.parent=17"
      _StyleDefs(216) =   "Splits(1).Columns(20).Style:id=214,.parent=13"
      _StyleDefs(217) =   "Splits(1).Columns(20).HeadingStyle:id=211,.parent=14"
      _StyleDefs(218) =   "Splits(1).Columns(20).FooterStyle:id=212,.parent=15"
      _StyleDefs(219) =   "Splits(1).Columns(20).EditorStyle:id=213,.parent=17"
      _StyleDefs(220) =   "Splits(1).Columns(21).Style:id=222,.parent=13"
      _StyleDefs(221) =   "Splits(1).Columns(21).HeadingStyle:id=219,.parent=14"
      _StyleDefs(222) =   "Splits(1).Columns(21).FooterStyle:id=220,.parent=15"
      _StyleDefs(223) =   "Splits(1).Columns(21).EditorStyle:id=221,.parent=17"
      _StyleDefs(224) =   "Named:id=33:Normal"
      _StyleDefs(225) =   ":id=33,.parent=0"
      _StyleDefs(226) =   "Named:id=34:Heading"
      _StyleDefs(227) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(228) =   ":id=34,.wraptext=-1"
      _StyleDefs(229) =   "Named:id=35:Footing"
      _StyleDefs(230) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(231) =   "Named:id=36:Selected"
      _StyleDefs(232) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(233) =   "Named:id=37:Caption"
      _StyleDefs(234) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(235) =   "Named:id=38:HighlightRow"
      _StyleDefs(236) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(237) =   "Named:id=39:EvenRow"
      _StyleDefs(238) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(239) =   "Named:id=40:OddRow"
      _StyleDefs(240) =   ":id=40,.parent=33"
      _StyleDefs(241) =   "Named:id=41:RecordSelector"
      _StyleDefs(242) =   ":id=41,.parent=34"
      _StyleDefs(243) =   "Named:id=42:FilterBar"
      _StyleDefs(244) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaMateriais.frx":27B7
      Height          =   315
      Left            =   2565
      TabIndex        =   1
      Top             =   3240
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "mate_tx_NomeBase"
      BoundColumn     =   "mate_cd_reduzido"
      Text            =   ""
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   4080
      Width           =   10005
      _Version        =   65536
      _ExtentX        =   17648
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton CmdInventario 
         Caption         =   "In&ventario"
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
         Left            =   6360
         TabIndex        =   13
         Top             =   15
         Width           =   1020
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
         Left            =   120
         TabIndex        =   3
         Top             =   15
         Width           =   1020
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
         Left            =   1320
         TabIndex        =   4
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
         Left            =   2610
         TabIndex        =   5
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton cmdSelecao 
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
         Left            =   3855
         TabIndex        =   6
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
         Left            =   5115
         TabIndex        =   7
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Cmdimprimir 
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
         Left            =   7600
         TabIndex        =   8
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
         Left            =   8860
         TabIndex        =   9
         Top             =   15
         Width           =   1020
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   120
      Top             =   5880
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
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaMateriais.frx":27CC
      Height          =   315
      Left            =   2565
      TabIndex        =   2
      Top             =   3600
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cere_Tx_Descricao"
      BoundColumn     =   "cere_cd_Pcr"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   2520
      Top             =   5880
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
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1508
      TabIndex        =   12
      Top             =   3660
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Material:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1178
      TabIndex        =   11
      Top             =   3300
      Width           =   1275
   End
End
Attribute VB_Name = "TelaMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim errLoop As ADODB.Error
Dim StrError As String
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer          ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String           ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String       ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long             ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String         ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean      'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String          'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String           'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String          'Atualizar o SQL Ativo após modificações de filtro e ordem
Dim XFL_ALMOXARIFADO As Long        'CODIGO DO ALMOXARIFADO ATIVO
Dim VetorInventario As New XArray   'Vetor utilizado no preenchimento do grid de inventário - Larissa 11/02/09


'Armazena valores globais do formulario
Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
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

Private Sub CboAlmoxarifado_Change()
    
   If CboAlmoxarifado.Text <> "" Then
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_SQL = "SELECT * FROM ConsGENMateriais WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & "'"
        xLocalDescricao = "Material"
        subCarregaDadosNV Adodc1, "", "mate_tx_NomeBase", "", XGT_SQL
        SubHabilitaBotoes
        filtra_especial = True
        subTelaValoresGlobais "G"
        PRIMEIRAVEZ = True
    End If
    
  End Sub

'Combo de localização
Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdDesmarcaTodosInvent_Click()
    TDBGridInventario.MoveFirst
    
    Do While Not TDBGridInventario.EOF
        TDBGridInventario.Columns("Inventario") = "N"
        TDBGridInventario.MoveNext
    Loop
End Sub

'Exclusão de regsitro
Private Sub CmdExcluir_Click()
    Dim opcao As Integer
    Dim Houve_Erro As Integer
    Dim XLO_EXISTE As Object        'objeto de pesquisa
    Dim Posicao As Variant
    
    If Not FunVerifica_Permissao("TelaMateriais", "4") Then Exit Sub
    Houve_Erro = False
    Posicao = Adodc1.Recordset.Bookmark
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM ITENS ENTRADA
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM ItensEntrada WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Item de Entrada. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM ITENS DE AF
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM ItensAF WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Item de AF. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM Cotacoes de Fornecedores
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM CotacoesFornecedores WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Cotacoes de Fornecedores. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM consiginacoes
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM Consignacoes WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Consiginacoes. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM ITENS DE saida
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM ItensSaida WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Item de Saida. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM ITENS DE solicitacoes
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM ItensSolicitacoes WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Item de Solicitações. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    'Verifica se MATERIAL POSSUI RELACIONAMENTO COM ITENS DE AF
    SubQOpenRecordset XLO_EXISTE, "SELECT * FROM ItensAF WHERE mate_cd_Reduzido =" & Adodc1.Recordset.Fields("mate_cd_Reduzido"), Estatico
    If Not XLO_EXISTE.EOF Then
        MsgBox "O Material possui Relacionamento com Item de AF. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        XLO_EXISTE.Close
        Exit Sub
    End If
    XLO_EXISTE.Close
    
    SubDesabilitaBotoes
    
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical + vbDefaultButton2, "CUIDADO") = vbYes Then 'Confirma exclusão
       Conexao.BeginTrans
       Conexao.Execute "DELETE FROM SaldoMateriais WHERE mate_cd_reduzido =" & Adodc1.Recordset.Fields("mate_cd_reduzido")
       Conexao.Execute "DELETE FROM UnidadesFornecimento WHERE mate_cd_reduzido =" & Adodc1.Recordset.Fields("mate_cd_reduzido")
       Conexao.Execute "DELETE FROM Materiais WHERE mate_cd_reduzido =" & Adodc1.Recordset.Fields("mate_cd_reduzido")
       Conexao.Execute "UPDATE Categorias SET cate_cd_UltCodEstoque = (SELECT CONVERT(VARCHAR, MAX(mate_cd_Estoque)) FROM Materiais WHERE cate_cd_Categoria = " & Right(Adodc1.Recordset.Fields("CodEstoque"), 4) & ") WHERE cate_cd_Categoria = " & Right(Adodc1.Recordset.Fields("CodEstoque"), 4)
       Conexao.CommitTrans
       If Houve_Erro = False Then
            FRM_QUANTID = funOperacaoQuantid("-")
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
       End If
    End If
    
    SubHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    'Posicionando o cursor na linha anterior - Lucas Santiago 22.01.09
    If Posicao > 1 Then
        Adodc1.Recordset.Bookmark = Posicao - 1
    End If
    
    Exit Sub

RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

'Larissa 12/02/09
'Grava as alterações dos materiais que fazem parte ou não do inventário
Private Sub CmdGravarInventario_Click()
    Dim SimInventario As String
    Dim NaoInventario As String
        
    On Error GoTo TrataErro
        
    SimInventario = ""
    NaoInventario = ""
    
    TDBGridInventario.MoveFirst
    
    Do While Not TDBGridInventario.EOF
        If TDBGridInventario.Columns("Inventario").Value = "N" Then
            NaoInventario = NaoInventario & TDBGridInventario.Columns("Código Reduzido").Value & ", "
        Else
            SimInventario = SimInventario & TDBGridInventario.Columns("Código Reduzido").Value & ", "
        End If
        
        TDBGridInventario.MoveNext
    Loop
    
    Conexao.BeginTrans
    
    'Executa o update dos materiais
    If (SimInventario <> "") Then
        SimInventario = "UPDATE SaldoMateriais SET slma_bl_inventario = 'S' WHERE cere_cd_Pcr = '" & _
                        XFL_ALMOXARIFADO & "' AND mate_cd_Reduzido IN (" & _
                        Mid(SimInventario, 1, Len(SimInventario) - 2) & ")"
        Conexao.Execute SimInventario
    End If
    
    If (NaoInventario <> "") Then
        NaoInventario = "UPDATE SaldoMateriais SET slma_bl_inventario = 'N' WHERE cere_cd_Pcr = '" & _
                        XFL_ALMOXARIFADO & "' AND mate_cd_Reduzido IN (" & _
                        Mid(NaoInventario, 1, Len(NaoInventario) - 2) & ")"
        Conexao.Execute NaoInventario
    End If
    
    Conexao.CommitTrans
    
    Adodc1.Refresh
    CmdCancelarInventario_Click
    
    Exit Sub
    
TrataErro:
    Conexao.RollbackTrans
    funTrataErros (ComMensagem)
    CmdCancelarInventario_Click
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Unidade de Materiais")
    SubHabilitaBotoes
End Sub

'Larissa 11/02/09
'Exibe um painel com um grid contendo uma lista dos materiais
'(código estoque, nome do material e check box informando se o material faz parte ou não do inventário.
Private Sub CmdInventario_Click()
    
    Dim VetorCampos As Variant  'Vetor com os campos que serão preenchidos no grid
    Dim Sql As String           'String com a consulta sql
    Dim ResAvaliacao As Object  'Objeto para armazenar o resultado da consulta
    Dim Cont As Integer
    Dim x As Integer
        
    'Desabilita a tela de Materiais
    SubDesabilitaBotoes
    TDBGrid1.Enabled = False
    
    VetorCampos = Array("CodEstoque", "mate_cd_Reduzido", "mate_tx_NomeGenerico", "slma_bl_inventario")
    Sql = "SELECT CodEstoque, mate_cd_Reduzido, mate_tx_NomeGenerico, slma_bl_inventario FROM ConsGENMateriais WHERE cere_cd_Pcr='" & XFL_ALMOXARIFADO & "' ORDER BY CodEstoque"
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    
    'Redimensiona e limpa o vetor de inventário
    VetorInventario.ReDim 0, 0, 0, TDBGridInventario.Columns.Count - 1
    VetorInventario.Clear
    
    'Faz o link do grid Inventário com o vetor de inventário
    TDBGridInventario.Array = VetorInventario
        
    'Preenche o vetor de inventário
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If VetorInventario.UpperBound(1) <> 0 Or VetorInventario(0, 0) <> Empty Then
                VetorInventario.Insert 1, VetorInventario.UpperBound(1) + 1
            End If
            Cont = VetorInventario.UpperBound(1)
            For x = 0 To TDBGridInventario.Columns.Count - 1
                If VetorCampos(x) <> "" Then
                    subSetaVal VetorInventario, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
                End If
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    
    'Atualiza o grid com os materiais do inventário
    TDBGridInventario.ReBind
    
    ResAvaliacao.Close
    Set ResAvaliacao = Nothing
    
    PanInventario.Visible = True
End Sub

'Fecha o formulario
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

'Seleção de filtro
Private Sub cmdSelecao_Click()
    Dim Fil As Integer
    SubDesabilitaBotoes
    cmdSelecao.Enabled = False
    Set Formulario = TelaMateriais
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"
    If Filtrou = True Then
        Fil = ContFil
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If
    SubHabilitaBotoes
    TDBGrid1.SetFocus
End Sub

Private Sub CmdCancelarInventario_Click()
    PanInventario.Visible = False
    SubHabilitaBotoes
    TDBGrid1.Enabled = True
End Sub

Private Sub CmdSelecionaTodosInvent_Click()
    TDBGridInventario.MoveFirst
    
    Do While Not TDBGridInventario.EOF
        TDBGridInventario.Columns("Inventario") = "S"
        TDBGridInventario.MoveNext
    Loop
    
End Sub

'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaMateriais
    
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_bl_AlmoxCentral DESC"
              
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
            Exit Sub
        Else
            Exit Sub
        End If
    End If
    
    XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr")
    
    CboAlmoxarifado.BoundText = XFL_ALMOXARIFADO
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    
    'subContaReg Adodc1
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Dim XLL_CODALMOX As Long
    Set Formulario = TelaMateriais
    
    'Call subAjustaTelaLoc
    
    'subAjustaTelaLoc
    Me.Top = 0
    Me.Height = Resolucaoy - 1380
    Me.Width = ResolucaoX - 60
    Me.Left = 5
    TDBGrid1.Top = 20
    TDBGrid1.Left = 75
    TDBGrid1.Width = Me.Width - 300
    TDBGrid1.Height = Me.Height - TDBGrid1.Top - PanBotoes.Height - cboLocalizar.Height - CboAlmoxarifado.Height - 150
    lblLocalizar.Top = Me.TDBGrid1.Top + TDBGrid1.Height + 50
    cboLocalizar.Top = TDBGrid1.Top + TDBGrid1.Height + 50
    LblAlmoxarifado.Top = Me.TDBGrid1.Top + TDBGrid1.Height + cboLocalizar.Height + 50
    CboAlmoxarifado.Top = TDBGrid1.Top + TDBGrid1.Height + cboLocalizar.Height + 50
    PanBotoes.Top = TDBGrid1.Top + TDBGrid1.Height + cboLocalizar.Height + CboAlmoxarifado.Height + 100
    PanBotoes.Left = 75 + (TDBGrid1.Width - PanBotoes.Width) / 2
    
    PanInventario.Top = (TDBGrid1.Height - PanInventario.Height) / 2 '02/12/09 - Patrícia
    PanInventario.Left = (TDBGrid1.Width - PanInventario.Width) / 2

    
    'seleciona os almoxarifados da empresa
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_bl_AlmoxCentral DESC"
              
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    XFL_ALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr")
    
    CboAlmoxarifado.BoundText = XFL_ALMOXARIFADO
    
    subManutencaoJanelasAtivas "I", "TelaMateriais"
    
    'Larissa 11/02/09
    PanInventario.Visible = False
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaMateriais"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdInserir.Enabled = True
    
    If Not FunTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
        cboLocalizar.Enabled = True
        CmdInventario.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
        CmdInventario.Enabled = False
    End If
    
    CmdSair.Enabled = True
    
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       cmdSelecao.Enabled = False
    Else
       cmdSelecao.Enabled = True
    End If
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    SubDesabilitaBotoes
    
    Set Formulario = TelaMateriais
    
    subTelaValoresGlobais "P"
    MdiPrincipal.MousePointer = vbHourglass
    TelaOrdem.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subTelaValoresGlobais "G"
    SubHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    
    If InStr(1, xLocalCampo, ",") > 0 Then
        cboLocalizar.ListField = Left(xLocalCampo, InStr(1, xLocalCampo, ",") - 1)
    Else
        cboLocalizar.ListField = xLocalCampo
    End If
    
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub
'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa inserção de registros
Private Sub CmdInserir_Click()
    If Not FunVerifica_Permissao("TelaMateriais", "2") Then Exit Sub
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmMateriais.XFL_ALMOXARIFADO = XFL_ALMOXARIFADO
    FrmMateriais.Show 1
    MdiPrincipal.MousePointer = vbDefault
    If Chave <> -1 Then
        FRM_QUANTID = funOperacaoQuantid("+")
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdInventario.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    If Not FunVerifica_Permissao("TelaMateriais", "3") Then Exit Sub
    Chave = Adodc1.Recordset.Fields("mate_cd_reduzido")
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    MdiPrincipal.MousePointer = vbHourglass
    FrmMateriais.XFL_ALMOXARIFADO = XFL_ALMOXARIFADO
    FrmMateriais.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub TDBGrid1_FormatText(ByVal ColIndex As Integer, Value As Variant, Bookmark As Variant)
    If ColIndex = 0 Then
        Value = FunCodigoReduzido(Value)
    End If
End Sub

' ativa FILTRO
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     cboLocalizar.BoundText = ""
     If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaMateriais
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub
