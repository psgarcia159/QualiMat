VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaEntradaMateriais 
   Caption         =   "Manutenção e Consulta das Notas Fiscais de Compras"
   ClientHeight    =   4560
   ClientLeft      =   1335
   ClientTop       =   2565
   ClientWidth     =   8925
   Icon            =   "TelaEntradaMateriais.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4560
   ScaleWidth      =   8925
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaEntradaMateriais.frx":08CA
      Height          =   3075
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   5424
      _LayoutType     =   4
      _RowHeight      =   30
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data de Entrega"
      Columns(0).DataField=   "enma_dt_Entrada"
      Columns(0).NumberFormat=   "General Date"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Fornecedor"
      Columns(1).DataField=   "focl_tx_fantasia"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Tipo Doc."
      Columns(2).DataField=   "tido_tx_descricao"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   112
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "N"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue=   "N - Estoque"
      Columns(3).ValueItems(0).DisplayValue.vt=   8
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "C"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue=   "C - Consumo"
      Columns(3).ValueItems(1).DisplayValue.vt=   8
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(2)._DefaultItem=   0
      Columns(3).ValueItems(2).Value=   "T"
      Columns(3).ValueItems(2).Value.vt=   8
      Columns(3).ValueItems(2).DisplayValue=   "T - Transferência"
      Columns(3).ValueItems(2).DisplayValue.vt=   8
      Columns(3).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   3
      Columns(3).Caption=   "Aplicação"
      Columns(3).DataField=   "enma_tx_aplicacaodireta"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Nº NF"
      Columns(4).DataField=   "enma_nr_NotaFiscal"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Série"
      Columns(5).DataField=   "enma_nr_Serie"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Nº Ordem"
      Columns(6).DataField=   "enma_nr_Ordem"
      Columns(6).NumberFormat=   "0000"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Data de Emissão"
      Columns(7).DataField=   "enma_dt_Emissao"
      Columns(7).NumberFormat=   "General Date"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor da Mercadoria"
      Columns(8).DataField=   "enma_vl_ValorMercadoria"
      Columns(8).NumberFormat=   "###,##0.#0"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Frete"
      Columns(9).DataField=   "enma_vl_Frete"
      Columns(9).NumberFormat=   "###,##0.#0"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Seguro"
      Columns(10).DataField=   "enma_vl_Seguro"
      Columns(10).NumberFormat=   "###,##0.#0"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Outras Despesas"
      Columns(11).DataField=   "enma_vl_OutrasDespesas"
      Columns(11).NumberFormat=   "###,##0.#0"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Descontos"
      Columns(12).DataField=   "enma_vl_Desconto"
      Columns(12).NumberFormat=   "###,##0.#0"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Total IPI"
      Columns(13).DataField=   "enma_vl_IPI"
      Columns(13).NumberFormat=   "###,##0.#0"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Total da Nota"
      Columns(14).DataField=   "TotalNota"
      Columns(14).NumberFormat=   "###,##0.#0"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Base Icms"
      Columns(15).DataField=   "enma_vl_BaseIcms"
      Columns(15).NumberFormat=   "###,##0.#0"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "% Icms"
      Columns(16).DataField=   "enma_vl_Icms"
      Columns(16).NumberFormat=   "###,##0.#0"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "Valor Icms"
      Columns(17).DataField=   "TotalIcms"
      Columns(17).NumberFormat=   "###,##0.#0"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "Centro de Resultados"
      Columns(18).DataField=   "cere_tx_Descricao"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Nat. Doc."
      Columns(19).DataField=   "enma_cd_NaturezaDocumento"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "SituacaoNota"
      Columns(20).DataField=   "enma_tx_Situacao"
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "Nº Lote Financeiro"
      Columns(21).DataField=   "enma_nr_NumeroLoteFinanceiro"
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "Frete FOB"
      Columns(22).DataField=   "frfo_vl_frete"
      Columns(22).NumberFormat=   "Standard"
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Natureza Operação"
      Columns(23).DataField=   "naop_tx_Generico"
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   24
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).AllowSizing=   -1  'True
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=24"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1799"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1720"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=3836"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=3757"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=516"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(1)._MinWidth=16"
      Splits(0)._ColumnProps(16)=   "Column(2).Width=2117"
      Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=2037"
      Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=516"
      Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(23)=   "Column(3).Width=2328"
      Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=2249"
      Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=516"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=1746"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=1667"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=514"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=1058"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=979"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=516"
      Splits(0)._ColumnProps(41)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(42)=   "Column(6).Width=1111"
      Splits(0)._ColumnProps(43)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(6)._WidthInPix=1032"
      Splits(0)._ColumnProps(45)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._ColStyle=513"
      Splits(0)._ColumnProps(47)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(48)=   "Column(7).Width=1852"
      Splits(0)._ColumnProps(49)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(7)._WidthInPix=1773"
      Splits(0)._ColumnProps(51)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(7)._ColStyle=513"
      Splits(0)._ColumnProps(53)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(54)=   "Column(8).Width=2037"
      Splits(0)._ColumnProps(55)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(56)=   "Column(8)._WidthInPix=1958"
      Splits(0)._ColumnProps(57)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(58)=   "Column(8)._ColStyle=514"
      Splits(0)._ColumnProps(59)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(60)=   "Column(9).Width=1429"
      Splits(0)._ColumnProps(61)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(9)._WidthInPix=1349"
      Splits(0)._ColumnProps(63)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(9)._ColStyle=514"
      Splits(0)._ColumnProps(65)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(66)=   "Column(10).Width=1614"
      Splits(0)._ColumnProps(67)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(68)=   "Column(10)._WidthInPix=1535"
      Splits(0)._ColumnProps(69)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(70)=   "Column(10)._ColStyle=514"
      Splits(0)._ColumnProps(71)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(72)=   "Column(11).Width=1720"
      Splits(0)._ColumnProps(73)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(74)=   "Column(11)._WidthInPix=1640"
      Splits(0)._ColumnProps(75)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(76)=   "Column(11)._ColStyle=514"
      Splits(0)._ColumnProps(77)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(78)=   "Column(12).Width=1746"
      Splits(0)._ColumnProps(79)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(80)=   "Column(12)._WidthInPix=1667"
      Splits(0)._ColumnProps(81)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(82)=   "Column(12)._ColStyle=514"
      Splits(0)._ColumnProps(83)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(84)=   "Column(13).Width=1614"
      Splits(0)._ColumnProps(85)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(13)._WidthInPix=1535"
      Splits(0)._ColumnProps(87)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(88)=   "Column(13)._ColStyle=514"
      Splits(0)._ColumnProps(89)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(90)=   "Column(13)._MinWidth=74212760"
      Splits(0)._ColumnProps(91)=   "Column(14).Width=1667"
      Splits(0)._ColumnProps(92)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(93)=   "Column(14)._WidthInPix=1588"
      Splits(0)._ColumnProps(94)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(95)=   "Column(14)._ColStyle=514"
      Splits(0)._ColumnProps(96)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(97)=   "Column(15).Width=1376"
      Splits(0)._ColumnProps(98)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(15)._WidthInPix=1296"
      Splits(0)._ColumnProps(100)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(15)._ColStyle=514"
      Splits(0)._ColumnProps(102)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(103)=   "Column(16).Width=1270"
      Splits(0)._ColumnProps(104)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(105)=   "Column(16)._WidthInPix=1191"
      Splits(0)._ColumnProps(106)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(107)=   "Column(16)._ColStyle=514"
      Splits(0)._ColumnProps(108)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(109)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(110)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(111)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(112)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(113)=   "Column(17)._ColStyle=514"
      Splits(0)._ColumnProps(114)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(115)=   "Column(17).AllowFocus=0"
      Splits(0)._ColumnProps(116)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(117)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(118)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(119)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(120)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(121)=   "Column(18).AllowSizing=0"
      Splits(0)._ColumnProps(122)=   "Column(18)._ColStyle=516"
      Splits(0)._ColumnProps(123)=   "Column(18).Visible=0"
      Splits(0)._ColumnProps(124)=   "Column(18).AllowFocus=0"
      Splits(0)._ColumnProps(125)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(126)=   "Column(19).Width=1323"
      Splits(0)._ColumnProps(127)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(128)=   "Column(19)._WidthInPix=1244"
      Splits(0)._ColumnProps(129)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(130)=   "Column(19).AllowSizing=0"
      Splits(0)._ColumnProps(131)=   "Column(19)._ColStyle=516"
      Splits(0)._ColumnProps(132)=   "Column(19).Visible=0"
      Splits(0)._ColumnProps(133)=   "Column(19).AllowFocus=0"
      Splits(0)._ColumnProps(134)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(135)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(136)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(137)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(138)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(139)=   "Column(20).AllowSizing=0"
      Splits(0)._ColumnProps(140)=   "Column(20)._ColStyle=516"
      Splits(0)._ColumnProps(141)=   "Column(20).Visible=0"
      Splits(0)._ColumnProps(142)=   "Column(20).FetchStyle=1"
      Splits(0)._ColumnProps(143)=   "Column(20).AllowFocus=0"
      Splits(0)._ColumnProps(144)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(145)=   "Column(21).Width=1773"
      Splits(0)._ColumnProps(146)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(147)=   "Column(21)._WidthInPix=1693"
      Splits(0)._ColumnProps(148)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(149)=   "Column(21)._ColStyle=514"
      Splits(0)._ColumnProps(150)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(151)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(152)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(153)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(154)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(155)=   "Column(22)._ColStyle=514"
      Splits(0)._ColumnProps(156)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(157)=   "Column(23).Width=4763"
      Splits(0)._ColumnProps(158)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(159)=   "Column(23)._WidthInPix=4683"
      Splits(0)._ColumnProps(160)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(161)=   "Column(23)._ColStyle=516"
      Splits(0)._ColumnProps(162)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(163)=   "Column(23).Order=24"
      Splits.Count    =   1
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
      _StyleDefs(20)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=16,.parent=87,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=102,.parent=87,.wraptext=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=99,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=100,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=101,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=20,.parent=87,.wraptext=-1"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=126,.parent=87"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=123,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=124,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=125,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=24,.parent=87,.alignment=1,.wraptext=-1"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=28,.parent=87"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=91"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=32,.parent=87,.alignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=88"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=89"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=91"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=46,.parent=87,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=43,.parent=88"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=44,.parent=89"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=45,.parent=91"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=54,.parent=87,.alignment=1"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=51,.parent=88"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=52,.parent=89"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=53,.parent=91"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=58,.parent=87,.alignment=1"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=88"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=89"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=91"
      _StyleDefs(72)  =   "Splits(0).Columns(10).Style:id=62,.parent=87,.alignment=1"
      _StyleDefs(73)  =   "Splits(0).Columns(10).HeadingStyle:id=59,.parent=88"
      _StyleDefs(74)  =   "Splits(0).Columns(10).FooterStyle:id=60,.parent=89"
      _StyleDefs(75)  =   "Splits(0).Columns(10).EditorStyle:id=61,.parent=91"
      _StyleDefs(76)  =   "Splits(0).Columns(11).Style:id=66,.parent=87,.alignment=1"
      _StyleDefs(77)  =   "Splits(0).Columns(11).HeadingStyle:id=63,.parent=88"
      _StyleDefs(78)  =   "Splits(0).Columns(11).FooterStyle:id=64,.parent=89"
      _StyleDefs(79)  =   "Splits(0).Columns(11).EditorStyle:id=65,.parent=91"
      _StyleDefs(80)  =   "Splits(0).Columns(12).Style:id=70,.parent=87,.alignment=1"
      _StyleDefs(81)  =   "Splits(0).Columns(12).HeadingStyle:id=67,.parent=88"
      _StyleDefs(82)  =   "Splits(0).Columns(12).FooterStyle:id=68,.parent=89"
      _StyleDefs(83)  =   "Splits(0).Columns(12).EditorStyle:id=69,.parent=91"
      _StyleDefs(84)  =   "Splits(0).Columns(13).Style:id=78,.parent=87,.alignment=1"
      _StyleDefs(85)  =   "Splits(0).Columns(13).HeadingStyle:id=75,.parent=88"
      _StyleDefs(86)  =   "Splits(0).Columns(13).FooterStyle:id=76,.parent=89"
      _StyleDefs(87)  =   "Splits(0).Columns(13).EditorStyle:id=77,.parent=91"
      _StyleDefs(88)  =   "Splits(0).Columns(14).Style:id=118,.parent=87,.alignment=1"
      _StyleDefs(89)  =   "Splits(0).Columns(14).HeadingStyle:id=115,.parent=88"
      _StyleDefs(90)  =   "Splits(0).Columns(14).FooterStyle:id=116,.parent=89"
      _StyleDefs(91)  =   "Splits(0).Columns(14).EditorStyle:id=117,.parent=91"
      _StyleDefs(92)  =   "Splits(0).Columns(15).Style:id=82,.parent=87,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(15).HeadingStyle:id=79,.parent=88"
      _StyleDefs(94)  =   "Splits(0).Columns(15).FooterStyle:id=80,.parent=89"
      _StyleDefs(95)  =   "Splits(0).Columns(15).EditorStyle:id=81,.parent=91"
      _StyleDefs(96)  =   "Splits(0).Columns(16).Style:id=86,.parent=87,.alignment=1"
      _StyleDefs(97)  =   "Splits(0).Columns(16).HeadingStyle:id=83,.parent=88"
      _StyleDefs(98)  =   "Splits(0).Columns(16).FooterStyle:id=84,.parent=89"
      _StyleDefs(99)  =   "Splits(0).Columns(16).EditorStyle:id=85,.parent=91"
      _StyleDefs(100) =   "Splits(0).Columns(17).Style:id=122,.parent=87,.alignment=1,.wraptext=-1"
      _StyleDefs(101) =   "Splits(0).Columns(17).HeadingStyle:id=119,.parent=88"
      _StyleDefs(102) =   "Splits(0).Columns(17).FooterStyle:id=120,.parent=89"
      _StyleDefs(103) =   "Splits(0).Columns(17).EditorStyle:id=121,.parent=91"
      _StyleDefs(104) =   "Splits(0).Columns(18).Style:id=110,.parent=87"
      _StyleDefs(105) =   "Splits(0).Columns(18).HeadingStyle:id=107,.parent=88"
      _StyleDefs(106) =   "Splits(0).Columns(18).FooterStyle:id=108,.parent=89"
      _StyleDefs(107) =   "Splits(0).Columns(18).EditorStyle:id=109,.parent=91"
      _StyleDefs(108) =   "Splits(0).Columns(19).Style:id=106,.parent=87"
      _StyleDefs(109) =   "Splits(0).Columns(19).HeadingStyle:id=103,.parent=88"
      _StyleDefs(110) =   "Splits(0).Columns(19).FooterStyle:id=104,.parent=89"
      _StyleDefs(111) =   "Splits(0).Columns(19).EditorStyle:id=105,.parent=91"
      _StyleDefs(112) =   "Splits(0).Columns(20).Style:id=114,.parent=87"
      _StyleDefs(113) =   "Splits(0).Columns(20).HeadingStyle:id=111,.parent=88"
      _StyleDefs(114) =   "Splits(0).Columns(20).FooterStyle:id=112,.parent=89"
      _StyleDefs(115) =   "Splits(0).Columns(20).EditorStyle:id=113,.parent=91"
      _StyleDefs(116) =   "Splits(0).Columns(21).Style:id=74,.parent=87,.alignment=1"
      _StyleDefs(117) =   "Splits(0).Columns(21).HeadingStyle:id=71,.parent=88"
      _StyleDefs(118) =   "Splits(0).Columns(21).FooterStyle:id=72,.parent=89"
      _StyleDefs(119) =   "Splits(0).Columns(21).EditorStyle:id=73,.parent=91"
      _StyleDefs(120) =   "Splits(0).Columns(22).Style:id=130,.parent=87,.alignment=1"
      _StyleDefs(121) =   "Splits(0).Columns(22).HeadingStyle:id=127,.parent=88"
      _StyleDefs(122) =   "Splits(0).Columns(22).FooterStyle:id=128,.parent=89"
      _StyleDefs(123) =   "Splits(0).Columns(22).EditorStyle:id=129,.parent=91"
      _StyleDefs(124) =   "Splits(0).Columns(23).Style:id=50,.parent=87,.wraptext=-1"
      _StyleDefs(125) =   "Splits(0).Columns(23).HeadingStyle:id=47,.parent=88"
      _StyleDefs(126) =   "Splits(0).Columns(23).FooterStyle:id=48,.parent=89"
      _StyleDefs(127) =   "Splits(0).Columns(23).EditorStyle:id=49,.parent=91"
      _StyleDefs(128) =   "Named:id=33:Normal"
      _StyleDefs(129) =   ":id=33,.parent=0"
      _StyleDefs(130) =   "Named:id=34:Heading"
      _StyleDefs(131) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(132) =   ":id=34,.wraptext=-1"
      _StyleDefs(133) =   "Named:id=35:Footing"
      _StyleDefs(134) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(135) =   "Named:id=36:Selected"
      _StyleDefs(136) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(137) =   "Named:id=37:Caption"
      _StyleDefs(138) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(139) =   "Named:id=38:HighlightRow"
      _StyleDefs(140) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(141) =   "Named:id=39:EvenRow"
      _StyleDefs(142) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(143) =   "Named:id=40:OddRow"
      _StyleDefs(144) =   ":id=40,.parent=33"
      _StyleDefs(145) =   "Named:id=41:RecordSelector"
      _StyleDefs(146) =   ":id=41,.parent=34"
      _StyleDefs(147) =   "Named:id=42:FilterBar"
      _StyleDefs(148) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaEntradaMateriais.frx":08DF
      Height          =   315
      Left            =   2415
      TabIndex        =   1
      Top             =   3255
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "enma_dt_Entrada"
      BoundColumn     =   "enma_nr_Ordem"
      Text            =   ""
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   4080
      Width           =   8880
      _Version        =   65536
      _ExtentX        =   15663
      _ExtentY        =   661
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
      BevelOuter      =   0
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   120
         Picture         =   "TelaEntradaMateriais.frx":08F4
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   0
         Width           =   375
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
         Left            =   7800
         TabIndex        =   9
         Top             =   0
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
         Left            =   6600
         TabIndex        =   8
         Top             =   0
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
         Left            =   5400
         TabIndex        =   7
         Top             =   0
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
         Left            =   4200
         TabIndex        =   6
         Top             =   0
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
         Left            =   3000
         TabIndex        =   5
         Top             =   0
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
         Left            =   1800
         TabIndex        =   4
         Top             =   0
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
         Left            =   600
         TabIndex        =   3
         Top             =   0
         Width           =   1020
      End
   End
   Begin MSDataListLib.DataCombo CboAlmoxarifado 
      Bindings        =   "TelaEntradaMateriais.frx":0AA3
      Height          =   315
      Left            =   2415
      TabIndex        =   2
      Top             =   3615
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
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label LblLegenda 
      Alignment       =   2  'Center
      Caption         =   "Notas Pendentes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   600
      Left            =   7800
      TabIndex        =   13
      Top             =   3255
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.Label LblAlmoxarifado 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Almoxarifado:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   1380
      TabIndex        =   12
      Top             =   3675
      Width           =   945
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Localizar Data de Entrega:"
      ForeColor       =   &H00800000&
      Height          =   195
      Left            =   435
      TabIndex        =   10
      Top             =   3315
      Width           =   1890
   End
End
Attribute VB_Name = "TelaEntradaMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'==============================================================================================
'
Public XFT_ESTOQUEENTRADA  As String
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
Dim XFT_CODALMOXARIFADO As String   'CODIGO DO ALMOXARIFADO ATIVO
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
'SELECAO DE ALMOXARIFADO
Private Sub CboAlmoxarifado_Change()
    If CboAlmoxarifado.Text <> "" Then
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
        XGT_SQL = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & _
        XFT_CODALMOXARIFADO & "' "

'SELEÇÃO DA OPERAÇÃO
        Select Case XFT_ESTOQUEENTRADA
    
        'COMPRA
            Case "1"
                TelaCompra.Caption = "Manutenção e Consulta das Notas Fiscais de Compras"
                XGT_SQL = XGT_SQL & "AND enma_cd_NaturezaDocumento = '1'"
                TDBGrid1.Columns(21).Caption = "Nº Lote Financeiro"

        'DOAÇÃO
            Case "2"
                TelaDoacao.Caption = "Manutenção e Consulta das Notas Fiscais de Doação"
                XGT_SQL = XGT_SQL & "AND enma_cd_NaturezaDocumento = '2'"
                TDBGrid1.Columns(21).Caption = "Nº Lote Contabil"
                TDBGrid1.Columns("Aplicação").Visible = False
                TDBGrid1.Columns("Aplicação").AllowSizing = False
                TDBGrid1.Columns("Frete").Visible = False
                TDBGrid1.Columns("Frete").AllowSizing = False
                TDBGrid1.Columns("Seguro").Visible = False
                TDBGrid1.Columns("Seguro").AllowSizing = False
                TDBGrid1.Columns("Outras Despesas").Visible = False
                TDBGrid1.Columns("Outras Despesas").AllowSizing = False
                TDBGrid1.Columns("Descontos").Visible = False
                TDBGrid1.Columns("Descontos").AllowSizing = False
                TDBGrid1.Columns("Total IPI").Visible = False
                TDBGrid1.Columns("Total IPI").AllowSizing = False
                TDBGrid1.Columns("Total da Nota").Visible = False
                TDBGrid1.Columns("Total da Nota").AllowSizing = False
                TDBGrid1.Columns("Base Icms").Visible = False
                TDBGrid1.Columns("Base Icms").AllowSizing = False
                TDBGrid1.Columns("% Icms").Visible = False
                TDBGrid1.Columns("% Icms").AllowSizing = False
                TDBGrid1.Columns("Valor Icms").Visible = False
                TDBGrid1.Columns("Valor Icms").AllowSizing = False
                TDBGrid1.Columns("Frete FOB").Visible = False
                TDBGrid1.Columns("Frete FOB").AllowSizing = False
                
        'CONSIGNAÇÃO REMESSA
            Case "3"
                TelaRemessa.Caption = "Manutenção e Consulta das Remessas de Consignação"
                XGT_SQL = XGT_SQL & "AND enma_cd_NaturezaDocumento = '3'"
                TDBGrid1.Columns("Aplicação").Visible = False
                TDBGrid1.Columns("Aplicação").AllowSizing = False
'                TDBGrid1.Columns("Nº Ordem").Visible = False
'                TDBGrid1.Columns("Nº Ordem").AllowSizing = False
                TDBGrid1.Columns("Frete").Visible = False
                TDBGrid1.Columns("Frete").AllowSizing = False
                TDBGrid1.Columns("Seguro").Visible = False
                TDBGrid1.Columns("Seguro").AllowSizing = False
                TDBGrid1.Columns("Outras Despesas").Visible = False
                TDBGrid1.Columns("Outras Despesas").AllowSizing = False
                TDBGrid1.Columns("Descontos").Visible = False
                TDBGrid1.Columns("Descontos").AllowSizing = False
                TDBGrid1.Columns("Total IPI").Visible = False
                TDBGrid1.Columns("Total IPI").AllowSizing = False
                TDBGrid1.Columns("Total da Nota").Visible = False
                TDBGrid1.Columns("Total da Nota").AllowSizing = False
                TDBGrid1.Columns("Base Icms").Visible = False
                TDBGrid1.Columns("Base Icms").AllowSizing = False
                TDBGrid1.Columns("% Icms").Visible = False
                TDBGrid1.Columns("% Icms").AllowSizing = False
                TDBGrid1.Columns("Valor Icms").Visible = False
                TDBGrid1.Columns("Valor Icms").AllowSizing = False
                TDBGrid1.Columns("Nº Lote Financeiro").Visible = False
                TDBGrid1.Columns("Nº Lote Financeiro").AllowSizing = False
                TDBGrid1.Columns("Frete FOB").Visible = False
                TDBGrid1.Columns("Frete FOB").AllowSizing = False
                
        'CONSIGNAÇÃO FATURAMENTO
            Case "7"
                TelaFatura.Caption = "Manutenção e Consulta das Faturas de Consignação"
                XGT_SQL = XGT_SQL & "AND enma_cd_NaturezaDocumento = '7'"
                TDBGrid1.Columns(21).Caption = "Nº Lote Financeiro"
                TDBGrid1.Columns("Aplicação").Visible = False
                TDBGrid1.Columns("Aplicação").AllowSizing = False
                TDBGrid1.Columns("Frete FOB").Visible = False
                TDBGrid1.Columns("Frete FOB").AllowSizing = False
        End Select
        'XGT_SQL = XGT_SQL & " ORDER BY enma_dt_Entrada DESC "
        xLocalDescricao = "Data de Entrega:"
        subCarregaDadosNV Adodc1, "ConsESTEntradaMateriais", "enma_dt_Entrada DESC, enma_nr_ordem DESC", "", XGT_SQL
        SubHabilitaBotoes
        filtra_especial = True
        subTelaValoresGlobais "G"
        PRIMEIRAVEZ = True
    End If
End Sub
'COMBO DE LOCALZAÇÃO DE REGISTRO
Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
  End If

End Sub

'EXCLUSAO DE REGISTRO
Private Sub CmdExcluir_Click()
    If XFT_ESTOQUEENTRADA = "1" Then
        If Not FunVerifica_Permissao("TelaEntradaCompra", "4") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "2" Then
        If Not FunVerifica_Permissao("TelaEntradaDoacao", "4") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "3" Then
        If Not FunVerifica_Permissao("TelaEntradaConsignacao", "4") Then Exit Sub
    End If

'VARIAVEIS
    Dim Houve_Erro      As Integer          'VARIAVEL PARA TRATAMENTO DE ERRO
    Dim XLL_NRNF        As Long             'NUMERO DA NF
    Dim XLT_NRFATURA    As String           'NUMERO DA FATURA NO FINANCEIRO
    Dim XLL_NRNFFRETE   As Long             'NUMERO DA NF DO FRETE FOB
    Dim XLT_NRFATFRETE  As String           'NUMERO DA FATURA NO FINANCEIRO - FRETE
    Dim XLT_TEMFRETE    As String           'INDICA SE NESTA NF TEM NF DE FRETE VINCULADA
    Dim XLT_MSG         As String           'MENSAGEM
    Dim XLB_APL         As Boolean          'É APLICAÇÃO DIRETA
    Dim XLB_AF          As Boolean          'POSSUI AF´S
    Dim VLX_ITENS       As New XArray       'ARRAY CONTENDO AS INFORMAÇÕES DO ITEM
    Dim XLI_NATITEM     As Integer          'OPÇÃO DE OBTER SALDO DO MATERIAL
    Dim XLO_NOTAFISCAL  As ADODB.Recordset  'QUERY DE NOTAS FISCAIS
    Dim XLO_DUPLICATA   As ADODB.Recordset  'QUERY DE DUPLICATA
    Dim XLO_ACRECDESCO  As ADODB.Recordset  'QUERY DE ACRECIMOS E DESCONTOS
    Dim XLO_FRETEFOB    As ADODB.Recordset  'QUERY DO FRETEFOB
    Dim XLO_ENTRADA     As ADODB.Recordset  'QUERY GERAL
    Dim XLO_SAIDA       As ADODB.Recordset  'QUERY GERAL
    Dim XLO_ITENS       As ADODB.Recordset  'QUERY DOS ITEMS
    Dim XLT_ALMOXCS     As String           'ALMOXARIFADO DA APLICAÇÃO DIRETA - QUANDO CONTROLA ESTOQUE
    Dim XLL_CHAVE       As Long             'CHAVE DO REGISTRO QUE VAI SER EXCLUIDO (APLICAÇÃO DIRETA OU NÃO)
  
    Houve_Erro = False
    SubDesabilitaBotoes

   '***************CONTABILIDADE*******************
   'verificar se possui módulo de contabilidade e  exporta base provisão
    If XGT_TIPOEXPORTACAO = "PC" Then
        If funMesFechado(Adodc1.Recordset.Fields("enma_dt_Emissao")) <> "A" Then
            MsgBox "Não é possível excluir a Nota selecionada, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
   '***********************************************

'ABRE QUERY PARA VERIFICAÇÕES DE NOTAS FISCAIS
    XGT_SQL = "SELECT nofi_cd_notafiscal, nofi_tx_status, nofi_tx_contabil, nofi_nr_fatura " & _
    "FROM NotasFiscais WHERE empr_cd_empresa=" & PCodEmpresa
    SubQOpenRecordset XLO_NOTAFISCAL, XGT_SQL, Estatico

'ABRE QUERY DE DUPLICATAS
    XGT_SQL = "SELECT * FROM Duplicatas"
    SubQOpenRecordset XLO_DUPLICATA, XGT_SQL, Estatico

'ABRE QUERY PARA VERIFICAÇÕES ACRECIMOS/DESCONTOS
    XGT_SQL = "SELECT dupl_nr_fatura FROM Duplicatas, DuplDescAcresc " & _
                "WHERE  Duplicatas.dupl_cd_duplicata = DuplDescAcresc.dupl_cd_duplicata " & _
                "GROUP BY dupl_nr_fatura"
    SubQOpenRecordset XLO_ACRECDESCO, XGT_SQL, Estatico

'ABRE QUERY DO FRETE FOB
    XGT_SQL = "SELECT * FROM FreteSFob"
    SubQOpenRecordset XLO_FRETEFOB, XGT_SQL, Estatico

'VERIFICA SITUAÇÃO DA NOTA NO FINANCEIRO
    If Adodc1.Recordset.Fields("enma_cd_NaturezaDocumento") = "1" Then 'SOMENTE NF DE COMPRA
        If FunNulo(Adodc1.Recordset.Fields("nofi_cd_notafiscal")) <> "" Then
            XLL_NRNF = FunNulo(Adodc1.Recordset.Fields("nofi_cd_notafiscal"))

            'VERIFICA SE A NF JÁ FOI REALIZADA
            XLO_NOTAFISCAL.Filter = "nofi_cd_notafiscal=" & XLL_NRNF
            If Not XLO_NOTAFISCAL.EOF Then
                XLT_NRFATURA = FunNulo(XLO_NOTAFISCAL.Fields("nofi_nr_fatura"))
                If XLO_NOTAFISCAL.Fields("nofi_tx_status") = "R" Then
                    MsgBox "A Nota Fiscal já foi Paga pelo Financeiro" & Chr(10) & _
                    "Esta Compra não pode ser excluída, " & Chr(10) & _
                    "Favor entrar em contato como o Setor Financeiro", vbCritical + _
                    vbOKOnly + vbApplicationModal, "ATENÇÃO"
                    SubHabilitaBotoes
                    XLO_NOTAFISCAL.Close
                    XLO_DUPLICATA.Close
                    XLO_ACRECDESCO.Close
                    XLO_FRETEFOB.Close
                    
                    Set XLO_NOTAFISCAL = Nothing
                    Set XLO_DUPLICATA = Nothing
                    Set XLO_ACRECDESCO = Nothing
                    Set XLO_FRETEFOB = Nothing
                    
                    Exit Sub
                Else
                    If XLO_NOTAFISCAL.Fields("nofi_tx_contabil") = "S" Then
                        MsgBox "A Nota Fiscal já foi Exportada para Contabilidade pelo " & _
                        "Financeiro" & Chr(10) & "Esta Compra não pode ser excluída, " & Chr(10) & _
                        "Favor entrar em contato como o Setor Financeiro", vbCritical + vbOKOnly + _
                        vbApplicationModal, "ATENÇÃO"
                        SubHabilitaBotoes
                        XLO_NOTAFISCAL.Close
                        XLO_DUPLICATA.Close
                        XLO_ACRECDESCO.Close
                        XLO_FRETEFOB.Close
                        
                        Set XLO_NOTAFISCAL = Nothing
                        Set XLO_DUPLICATA = Nothing
                        Set XLO_ACRECDESCO = Nothing
                        Set XLO_FRETEFOB = Nothing
                        Exit Sub
                    End If
                End If

                'VERIFICA SE EXISTE DUPLICATA REALIZADA
                XLO_DUPLICATA.Filter = "dupl_nr_fatura='" & XLT_NRFATURA & "' AND dupl_tx_Status='R'"
                If Not XLO_DUPLICATA.EOF Then
                    MsgBox "A Nota Fiscal já possui Duplicata paga." & Chr(10) & _
                    "Esta Compra não pode ser excluída, " & Chr(10) & _
                    "Favor entrar em contato como o Setor Financeiro", vbCritical + _
                    vbOKOnly + vbApplicationModal, "ATENÇÃO"
                    SubHabilitaBotoes
                    XLO_NOTAFISCAL.Close
                    XLO_DUPLICATA.Close
                    XLO_ACRECDESCO.Close
                    XLO_FRETEFOB.Close
                    
                    Set XLO_NOTAFISCAL = Nothing
                    Set XLO_DUPLICATA = Nothing
                    Set XLO_ACRECDESCO = Nothing
                    Set XLO_FRETEFOB = Nothing
                    Exit Sub
                End If

                'VERIFICA SE A NOTA POSSUI ALGUM ACRESCIMO/DESCONTO
                XLO_ACRECDESCO.Filter = "dupl_nr_fatura='" & XLT_NRFATURA & "'"
                If Not XLO_ACRECDESCO.EOF Then
                    MsgBox "A Nota Fiscal Possui Desconto/Acrescimo no Financeiro" & Chr(10) & _
                    "Esta Compra não pode ser Excluída, " & Chr(10) & _
                    "Favor entrar em Contato com o Financeiro", vbCritical + vbOKOnly + _
                    vbApplicationModal, "ATENÇÃO"
                    SubHabilitaBotoes
                    XLO_NOTAFISCAL.Close
                    XLO_DUPLICATA.Close
                    XLO_ACRECDESCO.Close
                    XLO_FRETEFOB.Close
                    
                    Set XLO_NOTAFISCAL = Nothing
                    Set XLO_DUPLICATA = Nothing
                    Set XLO_ACRECDESCO = Nothing
                    Set XLO_FRETEFOB = Nothing
                    Exit Sub
                End If
            End If
        End If
    End If

'VERIFICA SE POSSUI FRETE FOB, CASO TENHA, VERIFICA COMO ESTA A NOTA FRETE FOB NO FINANCEIRO
    XLT_TEMFRETE = "N"
    If Adodc1.Recordset.Fields("enma_tx_FreteFob").Value = "S" Then
        XLO_FRETEFOB.Filter = "enma_nr_Ordem=" & Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        XLT_TEMFRETE = "S"
        If Not XLO_FRETEFOB.EOF Then
            XLL_NRNFFRETE = FunNuloVal(XLO_FRETEFOB.Fields("nofi_cd_notafiscal").Value)

            'VERIFICA SE A NF FRETE JÁ FOI REALIZADA
            XLO_NOTAFISCAL.Filter = "nofi_cd_notafiscal=" & XLL_NRNFFRETE
            If Not XLO_NOTAFISCAL.EOF Then
                XLT_NRFATFRETE = FunNulo(XLO_NOTAFISCAL.Fields("nofi_nr_fatura"))
                If XLO_NOTAFISCAL.Fields("nofi_tx_status") = "R" Then
                    MsgBox "A Nota Fiscal do Frete já foi Paga pelo Finaneiro" & Chr(10) & _
                    "Esta Compra não pode ser excluída, " & Chr(10) & _
                    "Favor entrar em contato como o Financeiro", vbCritical + _
                    vbOKOnly + vbApplicationModal, "ATENÇÃO"
                    SubHabilitaBotoes
                    XLO_NOTAFISCAL.Close
                    XLO_DUPLICATA.Close
                    XLO_ACRECDESCO.Close
                    XLO_FRETEFOB.Close
                    
                    Set XLO_NOTAFISCAL = Nothing
                    Set XLO_DUPLICATA = Nothing
                    Set XLO_ACRECDESCO = Nothing
                    Set XLO_FRETEFOB = Nothing
                    Exit Sub
                Else
                    If XLO_NOTAFISCAL.Fields("nofi_tx_contabil") = "S" Then
                        MsgBox "A Nota Fiscal do Frete já foi Exportada para Contabilidade pelo " & _
                        "Finaneiro" & Chr(10) & "Esta Compra não pode ser excluída, " & Chr(10) & _
                        "Favor entrar em contato como o Financeiro", vbCritical + vbOKOnly + _
                        vbApplicationModal, "ATENÇÃO"
                        SubHabilitaBotoes
                        XLO_NOTAFISCAL.Close
                        XLO_DUPLICATA.Close
                        XLO_ACRECDESCO.Close
                        XLO_FRETEFOB.Close
                        
                        Set XLO_NOTAFISCAL = Nothing
                        Set XLO_DUPLICATA = Nothing
                        Set XLO_ACRECDESCO = Nothing
                        Set XLO_FRETEFOB = Nothing
                        Exit Sub
                    End If
                End If

                'VERIFICA SE A NOTA POSSUI ALGUM ACRESCIMO/DESCONTO
                XLO_ACRECDESCO.Filter = "dupl_nr_fatura='" & XLT_NRFATFRETE & "'"
                If Not XLO_ACRECDESCO.EOF Then
                    If XLO_ACRECDESCO.Fields("EXISTE") > 0 Then
                        MsgBox "A Nota Fiscal de Frete Possui Desconto/Acrescimo no Financeiro" & _
                        Chr(10) & "Esta Compra não pode ser Excluída, " & Chr(10) & _
                        "Favor entrar em Contato com o Financeiro", vbCritical + vbOKOnly + _
                        vbApplicationModal, "ATENÇÃO"
                        SubHabilitaBotoes
                        XLO_NOTAFISCAL.Close
                        XLO_DUPLICATA.Close
                        XLO_ACRECDESCO.Close
                        XLO_FRETEFOB.Close
                        
                        Set XLO_NOTAFISCAL = Nothing
                        Set XLO_DUPLICATA = Nothing
                        Set XLO_ACRECDESCO = Nothing
                        Set XLO_FRETEFOB = Nothing
                        Exit Sub
                    End If
                End If
            End If
        End If
    End If

'FECHA QUERY DAS NOTAS
    XLO_NOTAFISCAL.Close
    XLO_DUPLICATA.Close
    XLO_ACRECDESCO.Close
    XLO_FRETEFOB.Close
    
    Set XLO_NOTAFISCAL = Nothing
    Set XLO_DUPLICATA = Nothing
    Set XLO_ACRECDESCO = Nothing
    Set XLO_FRETEFOB = Nothing
    
    XLT_MSG = ""

'VERIFICA SE É APLICAÇÃO DIRETA
    XLT_ALMOXCS = ""
    If FunNulo(Adodc1.Recordset.Fields("enma_tx_AplicacaoDireta")) <> "N" Then
        XLB_APL = True
        XLT_MSG = "Esta Nota é Uma Aplicação Direta"
'        If FunNulo(Adodc1.Recordset.Fields("ContrAlmoxSaida")) = "S" Then
        If FunNulo(Adodc1.Recordset.Fields("ContrAlmoxSaida")) = "S" And (Adodc1.Recordset.Fields("cere_cd_PCRSaida") <> XFT_CODALMOXARIFADO) Then
            XLT_ALMOXCS = Adodc1.Recordset.Fields("cere_cd_PCRSaida")
            XGT_SQL = "SELECT * FROM SaidaMateriais WHERE enma_nr_Ordem = " & CStr(Adodc1.Recordset.Fields("enma_nr_Ordem"))
            SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
            If Not XLO_SAIDA.EOF Then
                XLL_CHAVE = XLO_SAIDA.Fields("sama_nr_Ordem")
            End If
            XLO_SAIDA.Close
            XLL_CHAVE = 0
            XGT_SQL = "SELECT * FROM EntradaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CHAVE)
            SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
            If Not XLO_SAIDA.EOF Then
                XLL_CHAVE = XLO_SAIDA.Fields("enma_nr_Ordem")
            End If
        End If
    Else
        XLT_MSG = ""
        XLB_APL = False
    End If

'VERIFICA SE POSSUI AF
    If FunNulo(Adodc1.Recordset.Fields("enma_tx_PossuiAF")) = "S" And _
       Adodc1.Recordset.Fields("enma_cd_NaturezaDocumento") = "1" Then
        XLB_AF = True
        If XLT_MSG = "" Then
            XLT_MSG = "Esta Nota possui AF´s "
        Else
            XLT_MSG = XLT_MSG & " e possui AF´s "
        End If
    Else
        XLB_AF = False
    End If
    If FunNulo(XLT_MSG) <> "" Then
        XLT_MSG = XLT_MSG & ", "
    End If

'VERIFICA SE NO CASO DE REMESSA DE CONSIGNAÇÃO, ESTA JA FOI FATURADA
    If XFT_ESTOQUEENTRADA = "3" Then
        XGT_SQL = "SELECT sum(cons_vl_QuantFaturado) as FATURAS FROM Consignacoes " & _
        " WHERE enma_nr_Ordem = " & Adodc1.Recordset.Fields("enma_nr_Ordem")
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
        If Not XLO_ENTRADA.EOF Then
            If XLO_ENTRADA.Fields("FATURAS") <> 0 Then
                MsgBox "Esta Remessa não pode ser Excluida, Pois já existe fatura Relacionada " & _
                "a Ela", vbCritical + vbApplicationModal + vbOKOnly, "ATENÇÃO"
                SubHabilitaBotoes
                XLO_ENTRADA.Close
                Exit Sub
            End If
        End If
        XLO_ENTRADA.Close
        Set XLO_ENTRADA = Nothing
        
    End If

'SELECIONA OS DADOS DO ITEM
    XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & _
    Adodc1.Recordset.Fields("enma_nr_Ordem").Value
    SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
    VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 15
    XGI_INDICE = -1
    Do While Not XLO_ITENS.EOF
        XGI_INDICE = XGI_INDICE + 1
        VLX_ITENS(XGI_INDICE, 0) = Format(XLO_ITENS!mate_cd_Reduzido, "00000") & "-" _
                                   & XLO_ITENS!mate_nr_Digito
        VLX_ITENS(XGI_INDICE, 1) = FunNulo(XLO_ITENS!mate_tx_NomeGenerico.Value)
        VLX_ITENS(XGI_INDICE, 3) = XLO_ITENS.Fields("unfo_cd_UnidadeFornecimento").Value
        VLX_ITENS(XGI_INDICE, 9) = XLO_ITENS.Fields("mate_cd_Reduzido").Value
        VLX_ITENS(XGI_INDICE, 4) = FunConverteUnContrPadrao(VLX_ITENS(XGI_INDICE, 9), _
            VLX_ITENS(XGI_INDICE, 3), XLO_ITENS.Fields("iten_vl_QuantItem"))
        VLX_ITENS(XGI_INDICE, 14) = XLO_ITENS.Fields("iten_cd_NaturezaItem").Value
        VLX_ITENS(XGI_INDICE, 15) = XLO_ITENS.Fields("iten_tx_ListaAf").Value
        XLO_ITENS.MoveNext
    Loop
    XLO_ITENS.Close
    Set XLO_ITENS = Nothing

'VERIFICA SE A EXCLUSÃO DOS ITENS NÃO IRAR PROVOCAR SALDO NEGATIVO, CASO NÃO SEJA UMA APL
'E QUANDO UMA APL QUE CONTROLA ESTOQUE
    Dim XLF_QTDNORMAL     As Double
    Dim XLF_QTDDOADO      As Double
    Dim XLF_QTDCONSIGNADO As Double
    If Not XLB_APL Then
        XLT_ALMOXCS = CboAlmoxarifado.BoundText
        XLL_CHAVE = Adodc1.Recordset.Fields("enma_nr_Ordem").Value
    End If
    If XLT_ALMOXCS <> "" Then
        For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
            XLF_QTDNORMAL = 0
            XLF_QTDDOADO = 0
            XLF_QTDCONSIGNADO = 0
            Select Case VLX_ITENS(XGI_INDICE, 14)
                Case "N"
                    XLF_QTDNORMAL = VLX_ITENS(XGI_INDICE, 4)
                Case "D"
                    XLF_QTDDOADO = VLX_ITENS(XGI_INDICE, 4)
                Case "C"
                    XLF_QTDCONSIGNADO = VLX_ITENS(XGI_INDICE, 4)
            End Select
            If funChecaSaldo("*E", _
                             TDBGrid1.Columns("Data de Entrega"), _
                             TDBGrid1.Columns("Data de Entrega"), _
                             XLT_ALMOXCS, _
                             XLL_CHAVE, _
                             VLX_ITENS(XGI_INDICE, 0), _
                             VLX_ITENS(XGI_INDICE, 1), _
                             VLX_ITENS(XGI_INDICE, 3), _
                             VLX_ITENS(XGI_INDICE, 9), _
                             XLF_QTDNORMAL, _
                             XLF_QTDDOADO, _
                             XLF_QTDCONSIGNADO) Then
                Exit Sub
            End If
        Next
    End If

'CONFIRMA EXCLUSÃO
    If MsgBox(XLT_MSG & "Confirma Remoção do Registro ?", _
        vbQuestion + vbYesNo + vbApplicationModal + vbDefaultButton2, "CUIDADO") = vbYes Then

        Screen.MousePointer = vbHourglass
        On Error GoTo RotuloErro

'EXCLUI TABELAS RELACIONADAS
        Conexao.BeginTrans

        'EXCLUI TODA A APLICAÇÃO DIRETA DA NOTA
        If XLB_APL Then
            subExcluiApl Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        End If

        'EXCLUI TODA A AF DA NOTA
        If XLB_AF Then
            subExcluiAF Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        End If

        'CASO SEJA UM FATURA DE CONSIGNAÇÃO, REFAZ O SALDO DA CONSIGNAÇÃO
        If XFT_ESTOQUEENTRADA = 7 Then
            For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
                XGT_SQL = "UPDATE Consignacoes SET  " & _
                "  cons_vl_quantfaturado = cons_vl_quantfaturado - " & VLX_ITENS(XGI_INDICE, 4) & _
                ", cons_vl_QuantSaida = cons_vl_QuantSaida + " & VLX_ITENS(XGI_INDICE, 4) & _
                " WHERE cons_nr_Ordem=" & VLX_ITENS(XGI_INDICE, 0)
                Conexao.Execute XGT_SQL
            Next
        End If

        'APAGA TODAS AS REMESSA DE CONSIGNAÇOES RELACIONADAS
        If XFT_ESTOQUEENTRADA = "3" Then
            XGT_SQL = "DELETE FROM Consignacoes WHERE enma_nr_Ordem =" & _
            Adodc1.Recordset.Fields("enma_nr_Ordem").Value
            Conexao.Execute XGT_SQL
        End If

        'APAGA AS DUPLICATAS
        XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_nr_Fatura = '" & XLT_NRFATURA & "'"
        Conexao.Execute XGT_SQL

        'APAGA DISTRIBUIÇÃO
        XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal=" & XLL_NRNF
        Conexao.Execute XGT_SQL

        'APAGA A NOTA FISCAL
        XGT_SQL = "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal=" & XLL_NRNF
        Conexao.Execute XGT_SQL
        
        'APAGA OS DADOS RELACIONADOS COM A NF DE FRETE NO FINANCEIRO
        If XLT_TEMFRETE = "S" Then
            'APAGA AS DUPLICATAS
            XGT_SQL = "DELETE FROM Duplicatas WHERE dupl_nr_Fatura = '" & XLT_NRFATFRETE & "'"
            Conexao.Execute XGT_SQL
    
            'APAGA DISTRIBUIÇÃO
            XGT_SQL = "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal=" & XLL_NRNFFRETE
            Conexao.Execute XGT_SQL
    
            'APAGA A NOTA FISCAL
            XGT_SQL = "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal=" & XLL_NRNFFRETE
            Conexao.Execute XGT_SQL
        End If

        'CONDIÇÕES DE PAGAMENTO
        XGT_SQL = "DELETE FROM CondicoesPagamentoEntrada WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL

        'CONDIÇÕES DE PAGAMENTO FOB
        XGT_SQL = "DELETE FROM CondicoesPagamentoFob WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL

        'FRETE FOB
        XGT_SQL = "DELETE FROM FretesFob WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL

        'ITENS DE ENTRADA
        XGT_SQL = "DELETE FROM ItensEntrada WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL
        
        'CONTABILIDADE
        XGT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(Adodc1.Recordset.Fields("enma_nr_Ordem").Value) & " AND " & _
                          "lanc_tx_Origem = 'EE' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XGT_SQL
        'Caso a NF seja alterada pelo Financeiro, o registro contábil perde o registro do estoque,
        'daí temos que eliminar pelas características do financeiro
        'Só existirá um dos dois.
        XGT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_OrigemFin = " & CStr(XLL_NRNF) & " AND " & _
                          "lanc_tx_Origem = 'FN' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XGT_SQL
        
        'ITENS SAIDA MATERIAL
        Dim XLL_CHAVESAIDA As Long
        
        XGT_SQL = "SELECT * FROM SaidaMateriais WHERE enma_nr_Ordem = " & CStr(Adodc1.Recordset.Fields("enma_nr_Ordem"))
        SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
        If Not XLO_SAIDA.EOF Then
             XLL_CHAVESAIDA = XLO_SAIDA.Fields("sama_nr_Ordem")
        End If
        XLO_SAIDA.Close
        Set XLO_SAIDA = Nothing
           
        XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem = " & XLL_CHAVESAIDA
        Conexao.Execute XGT_SQL
        
        'SAIDA MATERIAL
        XGT_SQL = "DELETE FROM SaidaMateriais WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL
        
        'ENTRADA
        XGT_SQL = "DELETE FROM EntradaMateriais WHERE enma_nr_Ordem =" & _
        Adodc1.Recordset.Fields("enma_nr_Ordem").Value
        Conexao.Execute XGT_SQL

'ATUALIZA SALDO E CUSTO MEDIO
        SubSaldoCMTotal VLX_ITENS, True, Adodc1.Recordset.Fields("enma_dt_Emissao")
        Conexao.CommitTrans
'        Adodc1.Refresh
       
        If Houve_Erro = False Then
            FRM_QUANTID = funOperacaoQuantid("-")
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        End If
        
    End If
    SubHabilitaBotoes
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    Screen.MousePointer = vbDefault
    Exit Sub
RotuloErro:
    Conexao.RollbackTrans
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Screen.MousePointer = vbDefault
End Sub

Private Sub cmdExport_Click()
 Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
    
End Sub

'impressão da listagem
Private Sub cmdImprimir_Click()
    Dim XLT_MSG As String
    SubDesabilitaBotoes
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            XLT_MSG = "Listagem de Compras"
        Case 2
            XLT_MSG = "Listagem de Doação"
        Case 3
            XLT_MSG = "Listagem de Remessa de Consignação"
'        Case 4
'            XLT_MSG = "Listagem de Devolução de Centro de Custo"
        Case 7
            XLT_MSG = "Listagem de Fatura de Consignação"
'        Case 0
'            XLT_MSG = "Listagem de Ajuste de Inventário"
    End Select
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, XLT_MSG)
    SubHabilitaBotoes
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
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            Set Formulario = TelaCompra
        Case 2
            Set Formulario = TelaDoacao
        Case 3
            Set Formulario = TelaRemessa
        Case 7
            Set Formulario = TelaFatura
    End Select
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
'quando ativa o formulario
Private Sub Form_Activate()
'SELECIONA OS ALMOXARIFADOS DA EMPRESA
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_Tx_Descricao"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFT_CODALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFT_CODALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    CboAlmoxarifado.BoundText = XFT_CODALMOXARIFADO
    
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            Set Formulario = TelaCompra
            LblLegenda.Visible = True
        Case 2
            Set Formulario = TelaDoacao
        Case 3
            Set Formulario = TelaRemessa
        Case 7
            Set Formulario = TelaFatura
    End Select
    If Not PRIMEIRAVEZ Then
        subTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

'quando carrega o formulario
Private Sub Form_Load()
'SELECIONA FORMULARIO
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            Set Formulario = TelaCompra
        Case 2
            Set Formulario = TelaDoacao
        Case 3
            Set Formulario = TelaRemessa
        Case 7
            Set Formulario = TelaFatura
    End Select

'AJUSTA FORMULARIO
    SubAjustaTelaLocQualiEst
    LblLegenda.Top = CboAlmoxarifado.Top - 200

'SELECIONA OS ALMOXARIFADOS DA EMPRESA
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado = 'S' ORDER BY cere_bl_AlmoxCentral DESC"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico
    If DatAlmoxarifado.Recordset.RecordCount = 0 Then
        MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    CboAlmoxarifado.BoundColumn = "cere_cd_Pcr"
    CboAlmoxarifado.ListField = "cere_Tx_Descricao"
    XFT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
    XGT_CODALMOXARIFADO = DatAlmoxarifado.Recordset.Fields("cere_cd_pcr")
    CboAlmoxarifado.BoundText = XFT_CODALMOXARIFADO
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            subManutencaoJanelasAtivas "I", "TelaCompra"
        Case 2
            subManutencaoJanelasAtivas "I", "TelaDoacao"
        Case 3
            subManutencaoJanelasAtivas "I", "TelaRemessa"
        Case 7
            subManutencaoJanelasAtivas "I", "TelaFatura"
    End Select
    subContaReg Adodc1
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            subManutencaoJanelasAtivas "R", "TelaCompra"
        Case 2
            subManutencaoJanelasAtivas "R", "TelaDoacao"
        Case 3
            subManutencaoJanelasAtivas "R", "TelaRemessa"
        Case 7
            subManutencaoJanelasAtivas "R", "TelaFatura"
    End Select
        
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
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
        cboLocalizar.Enabled = False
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
    Select Case XFT_ESTOQUEENTRADA
        Case 1
            Set Formulario = TelaCompra
        Case 2
            Set Formulario = TelaDoacao
        Case 3
            Set Formulario = TelaRemessa
        Case 7
            Set Formulario = TelaFatura
    End Select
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
    If XFT_ESTOQUEENTRADA = "1" Then
        If Not FunVerifica_Permissao("TelaEntradaCompra", "2") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "2" Then
        If Not FunVerifica_Permissao("TelaEntradaDoacao", "2") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "3" Then
        If Not FunVerifica_Permissao("TelaEntradaConsignacao", "2") Then Exit Sub
    End If
'VERIFICA SE COTAÇÃO DO INDEXADOR ESTA ATUALIZADA
    If FunCotacao(CStr(Date)) Then
    'ABRE INCLUSAO DE ENTRADA
        Chave = -1
        XInserir = "I"
        cboLocalizar.Text = ""
        SubDesabilitaBotoes
        MdiPrincipal.MousePointer = vbHourglass
        FrmEntradaMateriais.XFT_CODALMOXARIFADO = XFT_CODALMOXARIFADO
        FrmEntradaMateriais.XFT_ESTOQUEENTRADA = XFT_ESTOQUEENTRADA
        FrmEntradaMateriais.Show 1
        MdiPrincipal.MousePointer = vbDefault
        If Chave <> "-1" Then
            FRM_QUANTID = funOperacaoQuantid("+")
            subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
            cboLocalizar.BoundText = Chave
            If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
        End If
        SubHabilitaBotoes
    End If
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
    Dim XLO_NOTAFISCAL As ADODB.Recordset

    If XFT_ESTOQUEENTRADA = "1" Then
        If Not FunVerifica_Permissao("TelaEntradaCompra", "3") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "2" Then
        If Not FunVerifica_Permissao("TelaEntradaDoacao", "3") Then Exit Sub
    ElseIf XFT_ESTOQUEENTRADA = "3" Then
        If Not FunVerifica_Permissao("TelaEntradaConsignacao", "3") Then Exit Sub
    End If
    Chave = Adodc1.Recordset.Fields("enma_nr_Ordem")
    XInserir = "A"
    xChave = Adodc1.Recordset.Bookmark
    SubDesabilitaBotoes
    
    'VERIFICA SE A NOTA POSSUI UMA DEVOLUÇÃO. SE POSSUIR A NOTA SÓ PODERÁ SER CONSULTADA
    If Not IsNull(Adodc1.Recordset.Fields("nofi_cd_notafiscal")) Then
        XGT_SQL = "SELECT nofi_cd_notaGlosaDev FROM NotasFiscais WHERE nofi_cd_NotaFiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ""
        SubQOpenRecordset XLO_NOTAFISCAL, XGT_SQL, Estatico
        If Not XLO_NOTAFISCAL.EOF Then
            If Not IsNull(XLO_NOTAFISCAL!nofi_cd_NotaGlosaDev) Then
                MsgBox "A nota possui devolução e não poderá ser alterada." + Chr(13) + "Exclua a devolução caso deseje alterar a nota original.", vbCritical, "ATENÇÃO"
            End If
        End If
        XLO_NOTAFISCAL.Close
    End If
    
    MdiPrincipal.MousePointer = vbHourglass
    FrmEntradaMateriais.XFT_CODALMOXARIFADO = XFT_CODALMOXARIFADO
    FrmEntradaMateriais.XFT_ESTOQUEENTRADA = XFT_ESTOQUEENTRADA
    FrmEntradaMateriais.Show 1
    MdiPrincipal.MousePointer = vbDefault
    subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    SubHabilitaBotoes
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If XFT_ESTOQUEENTRADA = 1 Then
        If TDBGrid1.Columns("SituacaoNota").CellValue(Bookmark) = "P" Then
            RowStyle.ForeColor = vbRed
        End If
    End If

End Sub


' ativa alteração via grid
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
     
     cboLocalizar.BoundText = ""
     If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Select Case XFT_ESTOQUEENTRADA
            Case 1
                Set Formulario = TelaCompra
            Case 2
                Set Formulario = TelaDoacao
            Case 3
                Set Formulario = TelaRemessa
            Case 7
                Set Formulario = TelaFatura
        End Select
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    SubHabilitaBotoes
End Sub
'exclusao de registro de af
Public Sub subExcluiAF(XLL_CODENTRADA As Long)
'VARIAVEIS
    Dim XLT_LISTAAF     As String           'LISTA DAS AF´S RELACIONADAS AS ENTRADA
    Dim XLL_AF          As Long             'CODIGO DA AF
    Dim XLT_NOTAFISCAL  As String           'NOTA FISCAL
    Dim XLO_ENTRADA     As ADODB.Recordset  'OBJETO QUE ARMAZENA A LISTA DE ITENS DA ENTRADA
    Dim XLO_AFS         As ADODB.Recordset  'OBJETO QUE ARMAZENA AS AF´S
    Dim XLO_ITEM        As ADODB.Recordset  'OBJETO QUE ARMAZENA OS ITENS NO RECEBIMENTO

'SELECIONA A NOTA FISCAL DA ENTRADA
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & XLL_CODENTRADA
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
    XLT_NOTAFISCAL = XLO_ENTRADA.Fields("enma_nr_NotaFiscal") & "/" & XLO_ENTRADA.Fields("enma_nr_Serie")
    XLO_ENTRADA.Close
    Set XLO_ENTRADA = Nothing
        
'SELECIONA AS AF´S RELACIOANDAS A ENTRADA
    XGT_SQL = "SELECT * FROM EntradaMateriaisAF WHERE enma_nr_Ordem = " & XLL_CODENTRADA
    SubQOpenRecordset XLO_AFS, XGT_SQL, Dinamico
    If Not XLO_AFS.EOF Then
        XLO_AFS.MoveFirst

    'APAGA OS ITENS DE RECEBIMENTO
        Do While Not XLO_AFS.EOF
        
            XLL_AF = XLO_AFS.Fields("aufo_cd_Codigo")
            
            XGT_SQL = "DELETE FROM RecebimentosAF WHERE aufo_cd_Codigo =" & _
                      XLL_AF & " AND reaf_tx_NotaFiscal = '" & XLT_NOTAFISCAL & "'"
            Conexao.Execute XGT_SQL
                        
            XGT_SQL = "UPDATE AutorizacoesFornecimentos " & _
                      "SET aufo_dt_Fechamento=Null " & _
                      "WHERE aufo_cd_Codigo =" & XLL_AF
            Conexao.Execute XGT_SQL
            XLO_AFS.MoveNext
        Loop
    End If
    XLO_AFS.Close

'APAGA RELACIONAMENTO ENTRE ENTRADA E AF´S
    XGT_SQL = "DELETE FROM EntradaMateriaisAF WHERE enma_nr_Ordem = " & XLL_CODENTRADA
    Conexao.Execute XGT_SQL
End Sub

Public Sub subExcluiApl(XLL_CODENTRADA As Long)
'VARIAVEIS
    Dim XLL_CODCR       As Long             'COD DO CR DESTINO
    Dim XLB_CONTRALMOX  As Boolean          'VERIFICA SE CR CONTROCA ALMOXARIFADO
    Dim XLL_CODSAIDA    As Long             'COD DA SAIDA
    Dim XLL_CODENTRCR   As Long             'COD DE ENTRADA PARA CR QUE CONTROLA ALMOXARIFADO
    Dim VLX_ITENS       As New XArray       'ARRAY CONTENDO OS CODIGOS DOS ITENS
    Dim XLI_INDICE      As Integer          'INDICE
    Dim XLL_CODMATE     As Long             'CODIGO DO MATERIAL
    Dim XLT_NATITEM     As String           'NATUREZA DO ITEM
    Dim XLO_ENTRADA     As ADODB.Recordset  'OBJETO COM AS INFORMAÇÕES DA ENTRADA
    Dim XLO_CRALMOX     As ADODB.Recordset  'OBJETO COM AS INFORMAÇÕES DO CR
    Dim XLO_SAIDA       As ADODB.Recordset  'OBJETO COM AS INFORMAÇÕES DA SAIDA
    Dim XLO_ITENS       As ADODB.Recordset  'OBJETOS COM OS ITENS DA ENTRADA
        
'PEGA INFORMAÇÕES DA ENTRADA
    XGT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Ordem = " & XLL_CODENTRADA
    SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
    XLL_CODCR = XLO_ENTRADA.Fields("cere_cd_PcrSaida")
    XLO_ENTRADA.Close
    
'VERIFICA SE CR CONTROLA ALMOXARIFADO
    XGT_SQL = "SELECT * FROM CentroResultados WHERE cere_cd_Pcr = '" & XLL_CODCR & "'"
    SubQOpenRecordset XLO_CRALMOX, XGT_SQL, Estatico
    If XLO_CRALMOX.Fields("cere_bl_ContrAlmoxarifado") = "S" Then
        XLB_CONTRALMOX = True
    Else
        XLB_CONTRALMOX = False
    End If
    XLO_CRALMOX.Close
    Set XLO_CRALMOX = Nothing
    
'PEGA AS INFORMAÇÕES DA SAIDA
    XGT_SQL = "SELECT * FROM SaidaMateriais WHERE enma_nr_Ordem = " & XLL_CODENTRADA
    SubQOpenRecordset XLO_SAIDA, XGT_SQL, Estatico
    If Not XLO_SAIDA.EOF Then
        XLL_CODSAIDA = XLO_SAIDA.Fields("sama_nr_Ordem")
    End If
    XLO_SAIDA.Close
    Set XLO_SAIDA = Nothing
        
'SE CR CONTROLA ALMOXARIFADO
'    If XLB_CONTRALMOX Then
    If XLB_CONTRALMOX And (XLL_CODCR <> CLng(XFT_CODALMOXARIFADO)) Then
        XGT_SQL = "SELECT * FROM EntradaMateriais WHERE sama_nr_Ordem = " & XLL_CODSAIDA
        SubQOpenRecordset XLO_ENTRADA, XGT_SQL, Estatico
        
        'EXCLUI OS REGISTROS DAS TABELAS DE ENTRADA MATERIAIS E ITENS ENTRADA
        If Not XLO_ENTRADA.EOF Then
            XLL_CODENTRCR = XLO_ENTRADA.Fields("enma_nr_Ordem")
            
            'SELECIONA OS ITENS DESTA ENTRADA
            XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODENTRCR
            SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
            VLX_ITENS.ReDim 0, XLO_ITENS.RecordCount - 1, 0, 14
            XLI_INDICE = -1
            Do While Not XLO_ITENS.EOF
                XLI_INDICE = XLI_INDICE + 1
                XLL_CODMATE = XLO_ITENS.Fields("mate_cd_Reduzido")
                XLT_NATITEM = XLO_ITENS.Fields("iten_cd_NaturezaItem")
                VLX_ITENS(XLI_INDICE, 9) = XLL_CODMATE
                VLX_ITENS(XLI_INDICE, 14) = XLT_NATITEM
                XLO_ITENS.MoveNext
            Loop
            XLO_ITENS.Close
            Set XLO_ITENS = Nothing
            
            'APAGA TODOS OS ITENS DA ENTRADA DO CR DESTINO
            XGT_SQL = "DELETE FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODENTRCR
            Conexao.Execute XGT_SQL
    
            'APAGA A ENTRADA NO ALMOXARIFADO DESTINO
            XGT_SQL = "DELETE FROM EntradaMateriais WHERE enma_nr_Ordem = " & XLL_CODENTRCR
            Conexao.Execute XGT_SQL
    
            'REPROCESSA SALDO E CUSTO MEDIO DO ALMOXARIFADO DESTINO
            SubSaldoCMTotal VLX_ITENS, False, Adodc1.Recordset.Fields("enma_dt_Emissao") ', XLL_CODCR
        End If
    End If
    
'EXCLUSÃO DA SAIDA
    XGT_SQL = "DELETE FROM ItensSaida WHERE sama_nr_Ordem=" & XLL_CODSAIDA
    Conexao.Execute XGT_SQL
    
    XGT_SQL = "DELETE FROM SaidaMateriais WHERE sama_nr_Ordem=" & XLL_CODSAIDA
    Conexao.Execute XGT_SQL
    
    'DELETA SAIDA (CONSUMO) DA CONTABILIDADE
    XGT_SQL = "DELETE FROM Lancamentos " & _
                "WHERE lanc_cd_Estoque = " & CStr(XLL_CODSAIDA) & " AND " & _
                      "lanc_tx_Origem = 'EC' AND " & _
                      "empr_cd_empresa = " & CStr(PCodEmpresa)
    Conexao.Execute XGT_SQL
End Sub
