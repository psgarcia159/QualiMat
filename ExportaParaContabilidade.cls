VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ExportaParaContabilidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Public Sub Excluir(saida As SaidaMateriais, Conexao As ADODB.Connection)
    Dim cr As CentroResultado
    Set cr = saida.CrOrigem
    Conexao.Execute "DELETE FROM Lancamentos " & _
        "WHERE lanc_cd_Estoque = " & saida.NumeroOrdemSaida & " AND " & _
        "lanc_tx_Origem = 'EC' AND " & _
        "empr_cd_empresa = " & cr.empresa
        
End Sub

Public Sub Exportar(ByRef saida As SaidaMateriais, VLX_CONTCAT As XArrayDB, ByRef Conexao As ADODB.Connection)
'        Call subContabilizaSaida(VFX_ITENS, _
'        XFL_CODSAIDA, _
'        DatCrDestino.Recordset!cere_cd_PCR, _
'        CboCrDestino.Text, _
'        "RM" & TxtNRequisicao.Text, _
'        DtpDTMovimento.Value, "SAIDA")
'
        Dim XLI_LANCAMENTO As Integer
        Dim XLI_LOTE As Integer
        Dim XLO_CHECK As New ADODB.Recordset
        Dim XLI_X As Integer
        
        Conexao.Execute "DELETE FROM Lancamentos " & _
                        "WHERE lanc_cd_Estoque = " & saida.NumeroOrdemSaida & " AND " & _
                        "lanc_tx_Origem = 'EC' AND " & _
                        "empr_cd_empresa = " & saida.CrDestino.empresa
                
        'saida.GetValoresContabilizacao VLX_CONTCAT
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EC - Estoque Consumo
        'XLD_COMPETENCIA = DtpDTMovimento.Value
        XGT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(saida.DataSaida, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EC' AND " & _
                        "empr_cd_empresa = " & saida.CrDestino.empresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        
        SubQOpenRecordset XLO_CHECK, XGT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(saida.DataSaida))
            XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        
        For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
        
            'XLI_LANCAMENTO = XLI_LANCAMENTO + 1
            XLI_LANCAMENTO = funDefinirCodigoLanc(saida.DataSaida, XLI_LOTE)
            XGT_SQL = "INSERT INTO Lancamentos (" & _
                            "lanc_dt_Data, " & _
                            "lanc_nr_Lote, " & _
                            "lanc_cd_Lanc, " & _
                            "empr_cd_empresa, " & _
                            "plco_cd_Debito," & _
                            "cere_cd_pcrDebitar, " & _
                            "plco_cd_Credito, " & _
                            "cere_cd_pcrCreditar, " & _
                            "lanc_vl_valor," & _
                            "lanc_tx_historico, " & _
                            "lanc_tx_Origem, " & _
                            "lanc_cd_Estoque " & _
                            ") "
            XGT_SQL = XGT_SQL & " VALUES (" & _
                            FunNuloData(saida.DataSaida, NomeSgbd) & ", " & _
                            CStr(XLI_LOTE) & "," & _
                            CStr(XLI_LANCAMENTO) & "," & _
                            saida.CrDestino.empresa & ",'" & _
                            VLX_CONTCAT(XLI_X, 0) & "'," & _
                            saida.CrDestino.Id & ", '" & _
                            VLX_CONTCAT(XLI_X, 1) & "', " & _
                            "NULL" & ", " & _
                            "CONVERT(DECIMAL(18,2), " & FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & "), '" & _
                            "Consumo (" & saida.CrDestino.Nome & ") RM" & saida.NumeroRequisicao & "', '" & _
                            "EC" & "'," & _
                            CStr(saida.NumeroOrdemSaida) & _
                            ")"
            Conexao.Execute XGT_SQL
        Next

    

End Sub

