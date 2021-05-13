VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DAOSaidaMaterias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Public Function Update(ByRef saida As SaidaMateriais, ByRef Conexao As ADODB.Connection) As Boolean
    Dim i           As Integer
    Dim XLO_SAIDA   As New ADODB.Recordset
    i = 0
   
    Select Case saida.RowState
        Case "INSERIR"
            XGT_SQL = _
                "INSERT INTO saidamateriais (cere_cd_PcrOrigem, cere_cd_PcrDestino, sama_nr_Requisicao, sama_tx_AplicacaoDireta, sama_cd_NaturezaDocumento, sama_dt_Saida, sama_vl_TotalSaida, func_cd_operador) VALUES ( " & _
                "'" & saida.CrOrigem.Id & "', " & _
                "'" & saida.CrDestino.Id & "', " & _
                saida.NumeroRequisicao & ", " & _
                "'" & saida.AplicacaoDireta & "', " & _
                "'" & saida.NaturezaDocumento & "', " & _
                FunNuloData(saida.DataSaida, NomeSgbd) & ", " & _
                "CONVERT(DECIMAL(18,2), " & Replace(saida.valor, ",", ".") & "), " & _
                saida.Usuario & ")"
            
            'INSERE A SAIDA DO MATERIAL
            Conexao.Execute XGT_SQL
            
            'SELECIONA O NUMERO DA SAIDA PARA ARMAZENAR NO NUMERO DA NOTA FISCAL
            SubQOpenRecordset XLO_SAIDA, "SELECT @@IDENTITY as numeroOrdem", Dinamico
            

            saida.NumeroOrdemSaida = XLO_SAIDA!numeroOrdem
            
            XLO_SAIDA.Close
            Set XLO_SAIDA = Nothing
            
            'ALTERA O NUMERO DA NOTA FISCAL QUE VAI SER COMPOSTO PELO NUMERO DE ORDEM MAIS O ANO DO MOVIMENTO
            XGT_SQL = _
                "UPDATE saidamateriais SET " & _
                "   sama_nr_notafiscal = '" & Format(saida.NumeroOrdemSaida, "0000000/") & Format(saida.DataSaida, "YY") & "' " & _
                "WHERE " & _
                "   sama_nr_Ordem = " & saida.NumeroOrdemSaida
        
            Conexao.Execute XGT_SQL
                                                    
        Case "ALTERAR"
            XGT_SQL = _
                "UPDATE saidamateriais SET " & _
                "   cere_cd_PcrOrigem = '" & saida.CrOrigem.Id & "', " & _
                "   cere_cd_PcrDestino = '" & saida.CrDestino.Id & "', " & _
                "   sama_nr_Requisicao = " & saida.NumeroRequisicao & ", " & _
                "   sama_tx_AplicacaoDireta = '" & saida.AplicacaoDireta & "', " & _
                "   sama_cd_NaturezaDocumento = '" & saida.NaturezaDocumento & "', " & _
                "   sama_dt_Saida = " & FunNuloData(saida.DataSaida, NomeSgbd) & ", " & _
                "   sama_vl_TotalSaida = CONVERT(DECIMAL(18,2), " & Replace(saida.valor, ",", ".") & "), " & _
                "   func_cd_operador = " & saida.Usuario & " " & _
                "WHERE " & _
                "   sama_nr_ordem = " & saida.NumeroOrdemSaida
            'ALTERA A SAIDA DO MATERIAL
            Conexao.Execute XGT_SQL
                
        Case "EXCLUIR"
            Conexao.Execute "DELETE FROM consignacaoitenssaida WHERE sama_nr_ordem = " & saida.NumeroOrdemSaida
            Conexao.Execute "DELETE FROM itensaida WHERE sama_nr_ordem = " & saida.NumeroOrdemSaida
            Conexao.Execute "DELETE FROM saidamateriais WHERE sama_nr_ordem = " & saida.NumeroOrdemSaida
    End Select
    
    '#TODO: FAZER NA TELA
    'LblNumDoc.Caption = Format(XFL_CODSAIDA, "0000000/") & Format(DtpDTMovimento.Value, "YY")
    
    If saida.RowState <> "EXCLUIR" Then
       
        Conexao.Execute "DELETE FROM consignacaoitemsaida WHERE sama_nr_ordem = " & saida.NumeroOrdemSaida
        Conexao.Execute "DELETE FROM itenssaida WHERE sama_nr_ordem = " & saida.NumeroOrdemSaida
        
        Dim XLB_ENTREGOURM As Boolean
        
        For i = 1 To saida.ItensSaida.Count
        
            XLB_ENTREGOURM = False
            If saida.ItensSaida.item(i).SaldoComprado <> 0 Then
                XGT_SQL = _
                "INSERT INTO itenssaida (sama_nr_ordem, mate_cd_reduzido, itsa_cd_naturezaitem, itsa_cd_movestoque, unfo_cd_unidadefornecimento, itsa_vl_quantsaida, itsa_vl_unitario, itsa_vl_custoindexador, itsa_dt_movimento, itsa_dt_entrega) VALUES (" & _
                saida.NumeroOrdemSaida & ", " & _
                saida.ItensSaida.item(i).Material.CodigoReduzido & ", " & _
                "'N', " & _
                saida.ItensSaida.item(i).CodigoMovimentoEstoque & ", '" & _
                saida.ItensSaida.item(i).Material.UnidadesFornecimento.item(1).Codigo & "', " & _
                saida.ItensSaida.item(i).SaldoComprado & ", " & _
                Replace(saida.ItensSaida.item(i).ValorUnitario, ",", ".") & ", " & _
                Replace(saida.ItensSaida.item(i).ValorUnitarioIndexado, ",", ".") & ", " & _
                FunNuloData(saida.ItensSaida.item(i).DataMovimento, NomeSgbd) & ", "
                If IsDate(saida.ItensSaida.item(i).DataEntrega) Then
                    XGT_SQL = XGT_SQL & FunNuloData(saida.ItensSaida.item(i).DataEntrega, NomeSgbd) & ")"
                    XLB_ENTREGOURM = True
                Else
                    XGT_SQL = XGT_SQL & "NULL)"
                End If
               
                Conexao.Execute XGT_SQL
            End If
            
            If saida.ItensSaida.item(i).SaldoDoado <> 0 Then
                 XGT_SQL = _
                    "INSERT INTO itenssaida (sama_nr_ordem, mate_cd_reduzido, itsa_cd_naturezaitem, itsa_cd_movestoque, unfo_cd_unidadefornecimento, itsa_vl_quantsaida, itsa_vl_unitario, itsa_vl_custoindexador, itsa_dt_movimento, itsa_dt_entrega) VALUES (" & _
                    saida.NumeroOrdemSaida & ", " & _
                    saida.ItensSaida.item(i).Material.CodigoReduzido & ", " & _
                    "'D', " & _
                    saida.ItensSaida.item(i).CodigoMovimentoEstoque & ", '" & _
                    saida.ItensSaida.item(i).Material.UnidadesFornecimento.item(1).Codigo & "', " & _
                    saida.ItensSaida.item(i).SaldoDoado & ", " & _
                    Replace(saida.ItensSaida.item(i).ValorUnitario, ",", ".") & ", " & _
                    Replace(saida.ItensSaida.item(i).ValorUnitarioIndexado, ",", ".") & ", " & _
                    FunNuloData(saida.ItensSaida.item(i).DataMovimento, NomeSgbd) & ", "
                    If IsDate(saida.ItensSaida.item(i).DataEntrega) Then
                        XGT_SQL = XGT_SQL & FunNuloData(saida.ItensSaida.item(i).DataEntrega, NomeSgbd) & ")"
                        XLB_ENTREGOURM = True
                    Else
                        XGT_SQL = XGT_SQL & "NULL)"
                    End If
                
                Conexao.Execute XGT_SQL
            End If
            
            If saida.ItensSaida.item(i).SaldoConsignado <> 0 Then
                 XGT_SQL = _
                    "INSERT INTO itenssaida (sama_nr_ordem, mate_cd_reduzido, itsa_cd_naturezaitem, itsa_cd_movestoque, unfo_cd_unidadefornecimento, itsa_vl_quantsaida, itsa_vl_unitario, itsa_vl_custoindexador, itsa_dt_movimento, itsa_dt_entrega) VALUES (" & _
                    saida.NumeroOrdemSaida & ", " & _
                    saida.ItensSaida.item(i).Material.CodigoReduzido & ", " & _
                    "'C', " & _
                    saida.ItensSaida.item(i).CodigoMovimentoEstoque & ", '" & _
                    saida.ItensSaida.item(i).Material.UnidadesFornecimento.item(1).Codigo & "', " & _
                    saida.ItensSaida.item(i).SaldoConsignado & ", " & _
                    Replace(saida.ItensSaida.item(i).ValorUnitario, ",", ".") & ", " & _
                    Replace(saida.ItensSaida.item(i).ValorUnitarioIndexado, ",", ".") & ", " & _
                    FunNuloData(saida.ItensSaida.item(i).DataMovimento, NomeSgbd) & ", "
                    If IsDate(saida.ItensSaida.item(i).DataEntrega) Then
                        XGT_SQL = XGT_SQL & FunNuloData(saida.ItensSaida.item(i).DataEntrega, NomeSgbd) & ")"
                        XLB_ENTREGOURM = True
                    Else
                        XGT_SQL = XGT_SQL & "NULL)"
                    End If
                
                Conexao.Execute XGT_SQL
            End If
            
            XGT_SQL = "EXEC sp_CorrigeSaldoMateriais " & saida.ItensSaida.item(i).Material.CodigoReduzido
            Conexao.Execute XGT_SQL
            
            'ATUALIZA A TABELA DE SaidaMateriais IDENTIFICANDO SE TODA A RM JÁ FOI ENTREGUE
            If XLB_ENTREGOURM = True Then
                Conexao.Execute "UPDATE SaidaMateriais SET sama_tx_Entregue = 'S' WHERE sama_nr_Ordem = " & saida.NumeroOrdemSaida
            Else
                Conexao.Execute "UPDATE SaidaMateriais SET sama_tx_Entregue = 'N' WHERE sama_nr_Ordem = " & saida.NumeroOrdemSaida
            End If
                            
            XGT_SQL = _
                "UPDATE " & _
                "   consignacoes " & _
                "SET " & _
                "   consignacoes.cons_vl_quantsaida = tab.qtd " & _
                "FROM " & _
                "   (SELECT sum(cons_vl_quantutilizada) as qtd, mate_cd_reduzido " & _
                "   FROM consignacaoitemsaida " & _
                "   GROUP BY " & _
                "   mate_cd_reduzido) tab " & _
                "WHERE " & _
                "   tab.mate_cd_reduzido = consignacoes.mate_cd_reduzido AND " & _
                "   tab.mate_cd_reduzido = " & saida.ItensSaida.item(i).Material.CodigoReduzido & " AND " & _
                "   consignacoes.mate_cd_reduzido = " & saida.ItensSaida.item(i).Material.CodigoReduzido
                
            Conexao.Execute XGT_SQL
        Next
    End If
End Function

Public Function GetSaida(ByVal numeroOrdem As Integer) As SaidaMateriais
    Dim sql As String
    
End Function


