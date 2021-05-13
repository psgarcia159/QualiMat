Attribute VB_Name = "ModContabil"
Public Sub SubContabilizaInventario(XLT_TIPO As String, _
                                     XLL_CODMOVIMENTO As Long, _
                                     XLT_PCR As String, _
                                     XLT_NUMREQ As String, _
                                     XLD_COMPETENCIA As Date)
    Dim XLB_PROVISIONA As Boolean
    Dim VLX_CONTCAT         As New XArrayDB
    Dim XLT_CONTAESTOQUE    As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLT_CONTAFORNECEDOR As String
    Dim XLB_TESTA           As Boolean
    Dim XLI_CATEGORIA       As Integer
    Dim XLI_X               As Integer
    Dim XLT_DESCFORNECEDOR  As String
    Dim XLT_HISTORICO       As String
    Dim XLI_LOTE            As Integer
    Dim XLI_LANCAMENTO      As Integer
    'Dim XLD_COMPETENCIA     As Date
    Dim XLO_CHECK           As Object
    Dim XLT_SQL             As String
    Dim XLF_VLITEM          As Double
    Dim XLT_PCRCREDITAR     As String
    Dim XLT_PCRDEBITAR      As String
    Dim XLO_ITENS   As ADODB.Recordset
    'Dim XLL_CODSAIDA        As Long
    Dim XLT_DEBITAR         As String
    Dim XLT_CREDITAR        As String
    
    'Só contabiliza se o tipo de contabilização for Base Provisão
    If XGT_TIPOEXPORTACAO <> "PC" Then
        Exit Sub
    End If
    
    'Já está sendo checado em funChecarCampos
    'XLB_PROVISIONA = funProvisiona("G")   'Gravar
    XLB_PROVISIONA = True
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        'DISTRIBUIÇÃO
        'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
        VLX_CONTCAT.ReDim 0, 0, 0, 2
        'PEGA OS ITENS DA RM
        
    'SELECIONA A SAIDA
        If XLT_TIPO = "E" Then
            XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & CStr(XLL_CODMOVIMENTO) & _
                      " ORDER BY enma_nr_Ordem, CodReduzido, iten_cd_Codigo"
        Else
            XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CODMOVIMENTO) & _
                      " ORDER BY sama_nr_Ordem, CodReduzido, itsa_cd_Codigo"
        End If
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        Do While Not XLO_ITENS.EOF
            '#TODO: REVER ISTO. MULTIPLICAR O VALOR UNITARIO PELA SAIDA PODE ESTAR GERANDO VALORES DIFERENTES NA CONTABILIDADE. MELHOR PEGAR O VALOR DA SAIDA NA TABELA SAIDA DE MATERIAIS
            If XLT_TIPO = "E" Then
                XLF_VLITEM = (CDbl(FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value)) * FunNuloVal(XLO_ITENS!iten_vl_Unitarioitem.Value))
            Else
                XLF_VLITEM = (CDbl(FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)) * FunNuloVal(XLO_ITENS!itsa_vl_Unitario.Value))
            End If
            
            XLT_CONTAESTOQUE = ""
            XLT_CONTAAPLICACAO = ""
            XLB_TESTA = funChecaCategoria(XLO_ITENS!cate_cd_categoria.Value, XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
            If VLX_CONTCAT(0, 0) = Empty Then
                VLX_CONTCAT(0, 0) = XLT_CONTAAPLICACAO
                VLX_CONTCAT(0, 1) = XLT_CONTAESTOQUE
                VLX_CONTCAT(0, 2) = XLF_VLITEM
            Else
                XLI_CATEGORIA = -1
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) And _
                       XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 1) Then
                        XLI_CATEGORIA = XLI_X
                        Exit For
                    End If
                Next
                If XLI_CATEGORIA = -1 Then
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                    VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
                    VLX_CONTCAT(XLI_CATEGORIA, 1) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = 0
                End If
                VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + XLF_VLITEM
            End If
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
        
'        'Pegar a Conta do Fornecedor
'        DatFornecedor.Recordset.Bookmark = CboFornecedor(0).SelectedItem
'        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
'        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'EI - Estoque Inventario
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XLL_CODMOVIMENTO) & " AND " & _
                          "lanc_tx_Origem = 'EI' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        'Consumo
        If XLT_TIPO = "E" Then
            XLT_HISTORICO = "Inventário (Entrada) Nº " & XLT_NUMREQ
        Else
            XLT_HISTORICO = "Inventário (Saída) Nº " & XLT_NUMREQ
        End If
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EI - Estoque Inventário
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EI' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
            XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        If XLT_TIPO = "E" Then
'            XLT_DEBITAR = VLX_CONTCAT(0, 1)
'            XLT_CREDITAR = VLX_CONTCAT(0, 0)
            XLT_PCRCREDITAR = "'" & XLT_PCR & "'"
            XLT_PCRDEBITAR = "Null"
        Else
'            XLT_DEBITAR = VLX_CONTCAT(0, 0)
'            XLT_CREDITAR = VLX_CONTCAT(0, 1)
            XLT_PCRCREDITAR = "Null"
            XLT_PCRDEBITAR = "'" & XLT_PCR & "'"
        End If
        
        'Gravação dos Lançamentos
        If (PCliente <> "APAE") Then '07/12/09 - As operações de Entrada e Sáida de material não serão regsitradas na Contabilidade do Cliente Apae.
            For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                If XLT_TIPO = "E" Then
                    XLT_DEBITAR = VLX_CONTCAT(XLI_X, 1)
                    XLT_CREDITAR = VLX_CONTCAT(XLI_X, 0)
                Else
                    XLT_DEBITAR = VLX_CONTCAT(XLI_X, 0)
                    XLT_CREDITAR = VLX_CONTCAT(XLI_X, 1)
                End If
                'XLI_LANCAMENTO = XLI_LANCAMENTO + 1
                XLI_LANCAMENTO = funDefinirCodigoLanc(XLD_COMPETENCIA, XLI_LOTE)
                XLT_SQL = "INSERT INTO Lancamentos (" & _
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
                XLT_SQL = XLT_SQL & " VALUES (" & _
                                FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                                CStr(XLI_LOTE) & "," & _
                                CStr(XLI_LANCAMENTO) & "," & _
                                PCodEmpresa & ",'" & _
                                XLT_DEBITAR & "'," & _
                                XLT_PCRDEBITAR & ", '" & _
                                XLT_CREDITAR & "', " & _
                                XLT_PCRCREDITAR & ", " & _
                                FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & ", '" & _
                                XLT_HISTORICO & "', '" & _
                                "EI" & "'," & _
                                CStr(XLL_CODMOVIMENTO) & _
                                ")"
                Conexao.Execute XLT_SQL
            Next
        End If
    End If
    '***********************************************

End Sub


Sub subContabilizaSaida(VFX_ITENS As XArray, XFL_CODSAIDA As Long, XLT_CODPCR As String, XLT_DESCPCR As String, XLT_REQUISICAO As String, XLD_COMPETENCIA As Date, XLT_TIPO As String)
    Dim XLD_VENCIMENTO As Date
    Dim XLB_PROVISIONA As Boolean
    Dim VLX_CONTCAT         As New XArrayDB
    Dim XLT_CONTAESTOQUE    As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLT_CONTAFORNECEDOR As String
    Dim XLB_TESTA           As Boolean
    Dim XLI_CATEGORIA       As Integer
    Dim XLI_X               As Integer
    Dim XLT_DESCFORNECEDOR  As String
    Dim XLT_HISTORICO       As String
    Dim XLI_LOTE            As Integer
    Dim XLI_LANCAMENTO      As Integer
    Dim XLO_CHECK           As Object
    Dim XLT_SQL             As String
    Dim XLF_VLNOTA          As Double
    Dim XLF_VLNOTAIPI       As Double
    Dim XLF_VLITEM          As Double
    Dim XLF_PCITEM          As Double
    Dim XLT_PCR             As String
    Dim XLD_DATA            As String
    
    'Só contabiliza se o tipo de contabilização for Base Provisão
    If XGT_TIPOEXPORTACAO <> "PC" Then
        Exit Sub
    End If
    
    'Já está sendo checado em funChecarCampos
    'XLB_PROVISIONA = funProvisiona("G")   'Gravar
    XLB_PROVISIONA = True
    
    '***************CONTABILIDADE*******************
    If XLB_PROVISIONA Then
        'DISTRIBUIÇÃO
        'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
        VLX_CONTCAT.ReDim 0, 0, 0, 2
        'SELECIONA O VALOR DO ITEM NA NOTA
        For XGI_INDICE = 0 To VFX_ITENS.UpperBound(1)
            If XLT_TIPO = "SAIDA" Then
                XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 3) * VFX_ITENS(XGI_INDICE, 4))
                XLD_DATA = VFX_ITENS(XGI_INDICE, 10)
            ElseIf XLT_TIPO = "APL" Then
                XLF_VLITEM = (VFX_ITENS(XGI_INDICE, 4) * VFX_ITENS(XGI_INDICE, 5))
                XLD_DATA = "APL SEMPRE ENTRA"
            End If
            
            If XLD_DATA <> "" Then
                XLT_CONTAESTOQUE = ""
                XLT_CONTAAPLICACAO = ""
                If XLT_TIPO = "SAIDA" Then
                    XLB_TESTA = funChecaCategoria(VFX_ITENS(XGI_INDICE, 9), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
                ElseIf XLT_TIPO = "APL" Then
                    XLB_TESTA = funChecaCategoria(VFX_ITENS(XGI_INDICE, 13), XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
                End If
                If VLX_CONTCAT(0, 0) = Empty Then
                    VLX_CONTCAT(0, 0) = XLT_CONTAAPLICACAO
                    VLX_CONTCAT(0, 1) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(0, 2) = XLF_VLITEM
                Else
                    XLI_CATEGORIA = -1
                    For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                        If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) And _
                           XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 1) Then
                            XLI_CATEGORIA = XLI_X
                            Exit For
                        End If
                    Next
                    If XLI_CATEGORIA = -1 Then
                        VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                        XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                        VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
                        VLX_CONTCAT(XLI_CATEGORIA, 1) = XLT_CONTAESTOQUE
                        VLX_CONTCAT(XLI_CATEGORIA, 2) = 0
                    End If
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + XLF_VLITEM
                End If
            End If
        Next
        
'        'Pegar a Conta do Fornecedor
'        DatFornecedor.Recordset.Bookmark = CboFornecedor(0).SelectedItem
'        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
'        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'EC - Estoque Consumo
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XFL_CODSAIDA) & " AND " & _
                          "lanc_tx_Origem = 'EC' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        'Consumo
'        XLT_HISTORICO = "Consumo (" & CboCrDestino.Text & ") RM " & TxtNRequisicao.Text
'
'        XLT_PCR = "'" & DatCrDestino.Recordset!cere_cd_PCR & "'"
        XLT_HISTORICO = "Consumo (" & XLT_DESCPCR & ") " & XLT_REQUISICAO
        
        XLT_PCR = "'" & XLT_CODPCR & "'"
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EC - Estoque Consumo
        'XLD_COMPETENCIA = DtpDTMovimento.Value
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EC' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
            XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        'Gravação dos Lançamentos
        If (PCliente <> "APAE") Then '07/12/09 - As operações de Entrada e Sáida de material não serão registradas na Contabilidade do Cliente Apae.
                If VLX_CONTCAT(0, 0) <> Empty Then
                    For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                        'XLI_LANCAMENTO = XLI_LANCAMENTO + 1
                        XLI_LANCAMENTO = funDefinirCodigoLanc(XLD_COMPETENCIA, XLI_LOTE)
                        XLT_SQL = "INSERT INTO Lancamentos (" & _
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
                        XLT_SQL = XLT_SQL & " VALUES (" & _
                                        FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                                        CStr(XLI_LOTE) & "," & _
                                        CStr(XLI_LANCAMENTO) & "," & _
                                        PCodEmpresa & ",'" & _
                                        VLX_CONTCAT(XLI_X, 0) & "'," & _
                                        XLT_PCR & ", '" & _
                                        VLX_CONTCAT(XLI_X, 1) & "', " & _
                                        "Null" & ", " & _
                                        FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & ", '" & _
                                        XLT_HISTORICO & "', '" & _
                                        "EC" & "'," & _
                                        CStr(XFL_CODSAIDA) & _
                                        ")"
                        Conexao.Execute XLT_SQL
                    Next
                End If
        End If
    End If
    '***********************************************

End Sub


Public Sub SubContabilizaInventarioCorrigida(XLT_TIPO As String, _
                                     XLL_CODMOVIMENTO As Long, _
                                     XLT_PCR As String, _
                                     XLT_NUMREQ As String, _
                                     XLD_COMPETENCIA As Date)
    Dim XLB_PROVISIONA As Boolean
    Dim VLX_CONTCAT         As New XArrayDB
    Dim XLT_CONTAESTOQUE    As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLT_CONTAFORNECEDOR As String
    Dim XLB_TESTA           As Boolean
    Dim XLI_CATEGORIA       As Integer
    Dim XLI_X               As Integer
    Dim XLT_DESCFORNECEDOR  As String
    Dim XLT_HISTORICO       As String
    Dim XLI_LOTE            As Integer
    Dim XLI_LANCAMENTO      As Integer
    'Dim XLD_COMPETENCIA     As Date
    Dim XLO_CHECK           As Object
    Dim XLT_SQL             As String
    Dim XLF_VLITEM          As Double
    Dim XLT_PCRCREDITAR     As String
    Dim XLT_PCRDEBITAR      As String
    Dim XLO_ITENS   As ADODB.Recordset
    'Dim XLL_CODSAIDA        As Long
    Dim XLT_DEBITAR         As String
    Dim XLT_CREDITAR        As String
    
    'Só contabiliza se o tipo de contabilização for Base Provisão
    If XGT_TIPOEXPORTACAO <> "PC" Then
        Exit Sub
    End If
    
    'Já está sendo checado em funChecarCampos
    'XLB_PROVISIONA = funProvisiona("G")   'Gravar
    
    '***************CONTABILIDADE*******************
    'If XLB_PROVISIONA Then
        'DISTRIBUIÇÃO
        'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
        VLX_CONTCAT.ReDim 0, 0, 0, 2
        'PEGA OS ITENS DA RM
        
    'SELECIONA A SAIDA
        If XLT_TIPO = "E" Then
            XGT_SQL = "SELECT * FROM ConsESTItensEntradaMateriais WHERE enma_nr_Ordem = " & CStr(XLL_CODMOVIMENTO) & _
                      " ORDER BY enma_nr_Ordem, CodReduzido, iten_cd_Codigo"
        Else
            XGT_SQL = "SELECT * FROM ConsESTItensSaidaMateriais WHERE sama_nr_Ordem = " & CStr(XLL_CODMOVIMENTO) & _
                      " ORDER BY sama_nr_Ordem, CodReduzido, itsa_cd_Codigo"
        End If
        SubQOpenRecordset XLO_ITENS, XGT_SQL, Estatico
        Do While Not XLO_ITENS.EOF
            '#TODO: REVER ISTO. MULTIPLICAR O VALOR UNITARIO PELA SAIDA PODE ESTAR GERANDO VALORES DIFERENTES NA CONTABILIDADE. MELHOR PEGAR O VALOR DA SAIDA NA TABELA SAIDA DE MATERIAIS
            If XLT_TIPO = "E" Then
                XLF_VLITEM = (CDbl(FunNuloVal(XLO_ITENS!iten_vl_QuantItem.Value)) * FunNuloVal(XLO_ITENS!iten_vl_Unitarioitem.Value))
            Else
                XLF_VLITEM = (CDbl(FunNuloVal(XLO_ITENS!itsa_vl_QuantSaida.Value)) * FunNuloVal(XLO_ITENS!itsa_vl_Unitario.Value))
            End If
            
            XLT_CONTAESTOQUE = ""
            XLT_CONTAAPLICACAO = ""
            
            XLB_TESTA = funChecaCategoria(XLO_ITENS!cate_cd_categoria.Value, XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
            
            If VLX_CONTCAT(0, 0) = Empty Then
                VLX_CONTCAT(0, 0) = XLT_CONTAAPLICACAO
                VLX_CONTCAT(0, 1) = XLT_CONTAESTOQUE
                VLX_CONTCAT(0, 2) = XLF_VLITEM
            Else
                XLI_CATEGORIA = -1
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) And _
                       XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 1) Then
                        XLI_CATEGORIA = XLI_X
                        Exit For
                    End If
                Next
                If XLI_CATEGORIA = -1 Then
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                    VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
                    VLX_CONTCAT(XLI_CATEGORIA, 1) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = 0
                End If
                VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + XLF_VLITEM
            End If
            XLO_ITENS.MoveNext
        Loop
        XLO_ITENS.Close
        
'        'Pegar a Conta do Fornecedor
'        DatFornecedor.Recordset.Bookmark = CboFornecedor(0).SelectedItem
'        XLT_CONTAFORNECEDOR = DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")
'        XLT_DESCFORNECEDOR = DatFornecedor.Recordset.Fields("focl_tx_Fantasia")
        
        'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
        'EI - Estoque Inventario
        XLT_SQL = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_Estoque = " & CStr(XLL_CODMOVIMENTO) & " AND " & _
                          "lanc_tx_Origem = 'EI' AND " & _
                          "empr_cd_empresa = " & CStr(PCodEmpresa)
        Conexao.Execute XLT_SQL
        
        'Gravar os novos Lançamentos de acordo com o Tipo de NF que se está movimentando
        'Consumo
        If XLT_TIPO = "E" Then
            XLT_HISTORICO = "Inventário (Entrada) Nº " & XLT_NUMREQ
        Else
            XLT_HISTORICO = "Inventário (Saída) Nº " & XLT_NUMREQ
        End If
        
        'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
        'Origem = EI - Estoque Inventário
        XLT_SQL = "SELECT * FROM Lancamentos " & _
                  "WHERE lanc_dt_data = " & FunNuloData(XLD_COMPETENCIA, NomeSgbd) & " AND " & _
                        "lanc_tx_origem = 'EI' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa & _
                 " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If XLO_CHECK.EOF Then
            XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
            XLI_LANCAMENTO = 0
        Else
            XLI_LOTE = XLO_CHECK!lanc_nr_lote
            XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
        End If
        If XLT_TIPO = "E" Then
'            XLT_DEBITAR = VLX_CONTCAT(0, 1)
'            XLT_CREDITAR = VLX_CONTCAT(0, 0)
            XLT_PCRCREDITAR = "'" & XLT_PCR & "'"
            XLT_PCRDEBITAR = "Null"
        Else
'            XLT_DEBITAR = VLX_CONTCAT(0, 0)
'            XLT_CREDITAR = VLX_CONTCAT(0, 1)
            XLT_PCRCREDITAR = "Null"
            XLT_PCRDEBITAR = "'" & XLT_PCR & "'"
        End If
        
        'Gravação dos Lançamentos
        If (PCliente <> "APAE") Then '07/12/09 - As operações de Entrada e Sáida de material não serão regsitradas na Contabilidade do Cliente Apae.
            For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                If XLT_TIPO = "E" Then
                    XLT_DEBITAR = VLX_CONTCAT(XLI_X, 1)
                    XLT_CREDITAR = VLX_CONTCAT(XLI_X, 0)
                Else
                    XLT_DEBITAR = VLX_CONTCAT(XLI_X, 0)
                    XLT_CREDITAR = VLX_CONTCAT(XLI_X, 1)
                End If
                'XLI_LANCAMENTO = XLI_LANCAMENTO + 1
                XLI_LANCAMENTO = funDefinirCodigoLanc(XLD_COMPETENCIA, XLI_LOTE)
                XLT_SQL = "INSERT INTO Lancamentos (" & _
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
                XLT_SQL = XLT_SQL & " VALUES (" & _
                                FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                                CStr(XLI_LOTE) & "," & _
                                CStr(XLI_LANCAMENTO) & "," & _
                                PCodEmpresa & ",'" & _
                                XLT_DEBITAR & "'," & _
                                XLT_PCRDEBITAR & ", '" & _
                                XLT_CREDITAR & "', " & _
                                XLT_PCRCREDITAR & ", " & _
                                FunTrataFloat(VLX_CONTCAT(XLI_X, 2)) & ", '" & _
                                XLT_HISTORICO & "', '" & _
                                "EI" & "'," & _
                                CStr(XLL_CODMOVIMENTO) & _
                                ")"
                Conexao.Execute XLT_SQL
            Next
        End If
    'End If
    '***********************************************

End Sub


