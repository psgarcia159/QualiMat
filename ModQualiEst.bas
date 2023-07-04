Attribute VB_Name = "ModQualiEst"
Option Explicit
'************************************************
'Variaveis genericas ao modulo do QualiEst
'************************************************
Global XGT_ESTOQUEENTRADA   As String      'ARMAZENA A OPERAÇÃO DE ENTRADA QUE ESTA SENDO EFETUADA
Global XGT_ESTOQUESAIDA     As String      'ARMAZENA A OPERAÇÃO DE SAIDA QUE ESTA SENDO EFETUADA

'Global XGT_ALMOXARIFADOCENTRAL As String   'Define o almoxarifado central para a empresa que se está trabalhando
'Global XGT_ALMOXARIFADOUSUARIO As String   'Define o almoxarifado do usuário para a empresa que se está trabalhando

'QUEREIS
Global XGO_QUERYCOT As ADODB.Recordset  'QUERY DA COTAÇÃO DE MOEDA
Global XGO_QUERYCAT As ADODB.Recordset  'QUERY DA CATEGORIA
Global XGO_QUERYENT As ADODB.Recordset  'QUERY DA ENTRADA DE MATERIAIS ANALITICO
Global XGO_QUERYSAI As ADODB.Recordset  'QUERY DA ENTRADA DE MATERIAIS ANALITICO
Global XGO_QUERYBAL As ADODB.Recordset  'QUERY DO BALANCO
Global XGO_QUERYSAL As ADODB.Recordset  'QUERY DO BALANCO DE SALDO ANTERIOR
Global XGO_QUERYES0 As ADODB.Recordset  'QUERY DO ESTOQUE INICIAL
Global XGO_QUERYES1 As ADODB.Recordset  'QUERY DO ESTOQUE FINAL

'TELAS
Global TelaCompra   As TelaEntradaMateriais   'TELA DE COMPRA
Global TelaDoacao   As TelaEntradaMateriais   'TELA DE DOACAO
Global TelaRemessa  As TelaEntradaMateriais   'TELA DE REMESSA CONSIGNACAO
Global TelaFatura   As TelaEntradaMateriais   'TELA DE FATURA CONSIGNACAO
Global TelaInvEntra As TelaInvEntradaSaida    'TELA DE FATURA CONSIGNACAO
Global TelaInvsaida As TelaInvEntradaSaida    'TELA DE FATURA CONSIGNACAO
Global TelaRelSaidAnaliticoCC   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR CC
Global TelaRelSaidAnaliticoData   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR Data
Global TelaRelSaidSinteticoData   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR Data
Global TelaRelSaidSinteticoCC   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR CC
Global TelaRelSaidSinteticoCAT   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR CATEGORIA - sintético
Global TelaRelSaidAnaliticoCAT   As FrmRelSaidAnaliticoData   'TELA DE RELATÓRIO DE SAÍDA POR CATEGORIA - Analítico
Global TelaRelBalResPeriodo   As FrmRelBalAnalitico

Global XGT_CODALMOXARIFADO As String   'CODIGO DO ALMOXARIFADO ATIVO
Public Function funContCat(XLL_CATEGORIA As Long) As String
    Dim XLI_X As Integer
    Dim XLT_CATEGORIA As String
    Dim XLT_CARACTER As String
    Dim XLO_CATEGORIA   As Object
    Dim XLB_ACHOU As Boolean
    Dim XLB_EXISTE As Boolean
    Dim XLT_CODESTRUT As String
    Dim XLT_CONTAESTOQUE As String
    Dim XLT_CONTAAPLICACAO As String
    Dim XLT_CODESTCATEGORIA As String 'Armazena o código estruturado da categoria - Patrícia
    
    XLB_EXISTE = False
    XGT_SQL = "SELECT ctpl_cd_ContaEstoque, ctpl_cd_ContaAplicacao, cate_cd_Estruturado FROM ConsGENCategorias " & _
                "WHERE cate_cd_Categoria = " & CStr(XLL_CATEGORIA) & " AND " & _
                      "empr_cd_Empresa=" & PCodEmpresa
    SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
    XLT_CODESTRUT = FunNulo(XLO_CATEGORIA!cate_cd_estruturado)
    XLT_CONTAESTOQUE = ""
    XLT_CODESTCATEGORIA = XLO_CATEGORIA!cate_cd_estruturado
    
    'Verifica se é base caixa ou competência
    
    If IsNull(XLO_CATEGORIA!ctpl_cd_ContaEstoque) And IsNull(XLO_CATEGORIA!ctpl_cd_ContaAplicacao) Then
        'Achar o nivel anterior da categoria que se está checando
        XLT_CATEGORIA = XLT_CODESTRUT
        XLB_ACHOU = False
        For XLI_X = Len(XLT_CODESTRUT) To 1 Step -1
            XLT_CARACTER = Mid(XLT_CODESTRUT, XLI_X, 1)
            If XLT_CARACTER <> " " And XLT_CARACTER <> "." And Not XLB_ACHOU Then
                XLT_CATEGORIA = Left(XLT_CATEGORIA, XLI_X - 1) & " " & Right(XLT_CATEGORIA, (Len(XLT_CODESTRUT) - XLI_X))
                If XLI_X - 1 = 0 Then
                    XLB_ACHOU = True
                ElseIf Mid(XLT_CODESTRUT, XLI_X - 1, 1) = "." Then
                    XLB_ACHOU = True
                End If
            ElseIf XLB_ACHOU = True Then
                'Procurar Conta neste nível
                XGT_SQL = "SELECT ctpl_cd_ContaEstoque, ctpl_cd_ContaAplicacao FROM ConsGENCategorias " & _
                            "WHERE cate_cd_Estruturado='" & XLT_CATEGORIA & "' AND " & _
                                  "empr_cd_Empresa=" & PCodEmpresa
                SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
                If IsNull(XLO_CATEGORIA!ctpl_cd_ContaEstoque) Or IsNull(XLO_CATEGORIA!ctpl_cd_ContaAplicacao) Then
                    XLB_ACHOU = False
                Else
                    'Setar valores da Conta Aplicação e Conta Estoque
                    XLT_CONTAESTOQUE = XLO_CATEGORIA!ctpl_cd_ContaEstoque
                    XLT_CONTAAPLICACAO = XLO_CATEGORIA!ctpl_cd_ContaAplicacao
                    XLB_EXISTE = True
                    Exit For
                End If
            End If
        Next
        
        If Trim(XLT_CATEGORIA) <> ".  ." Then
            If XGT_TIPOEXPORTACAO <> "CX" Then
                'Setar valores Conta Estoque
                XLT_CONTAESTOQUE = (XLO_CATEGORIA!ctpl_cd_ContaEstoque)
            End If
            'Setar valores da Conta Aplicação
            XLT_CONTAAPLICACAO = XLO_CATEGORIA!ctpl_cd_ContaAplicacao
            
            XLB_EXISTE = True
        Else
            MsgBox "O Grupo da Categoria" + Str(XLT_CODESTCATEGORIA) + " não possui Conta de Estoque ou Aplicação cadastradas para o seu nível ou qualquer nível superior ao seu. Favor cadastrar.", vbInformation, "Atenção" 'Alteração em 13/02/09 - Patrícia. Anterior:MsgBox "O Grupo da Categoria" + Str(XLL_CATEGORIA) + " não possui Conta de Estoque ou Aplicação cadastradas para o seu nível ou qualquer nível superior ao seu. Favor cadastrar.", vbInformation, "Atenção"
            funContCat = "-1"
            Exit Function
        End If
    ElseIf (XGT_TIPOEXPORTACAO = "CX" And Not IsNull(XLO_CATEGORIA!ctpl_cd_ContaAplicacao)) Then
        XLT_CONTAAPLICACAO = XLO_CATEGORIA!ctpl_cd_ContaAplicacao
        XLB_EXISTE = True
    End If
   
    If XGT_TIPOEXPORTACAO <> "PC" Then
        funContCat = XLT_CONTAAPLICACAO
    Else
        funContCat = XLT_CONTAESTOQUE
    End If
    
End Function

Function FunChecarNumRM() As Long
    Dim XLL_NUMRM As Long
    Dim XLB_EXISTE As Boolean
    Dim XLO_EXISTE As Object
    Dim XLT_SQL As String
    
    
    XLB_EXISTE = False
    Do While Not XLB_EXISTE
        XLB_EXISTE = True
        'XLL_NUMRM = FunPegaGuardaUltimo("RM")
    
        SubQOpenRecordset XLO_EXISTE, "SELECT * FROM Empresas WHERE empr_cd_empresa =" & CStr(PCodEmpresa), Dinamico
        
        XLL_NUMRM = XLO_EXISTE!Ulti_nr_Requisicao + 1
        XLO_EXISTE!Ulti_nr_Requisicao = XLL_NUMRM
        
        XLO_EXISTE.Update
        XLO_EXISTE.Close
        
        
        XLT_SQL = "SELECT * FROM RequisicoesMateriais WHERE rema_cd_codigo = " & CStr(XLL_NUMRM)
        SubQOpenRecordset XLO_EXISTE, XLT_SQL, Estatico
        If Not XLO_EXISTE.EOF Then
            XLB_EXISTE = False
        End If
        XLO_EXISTE.Close
        XLT_SQL = "SELECT * FROM SaidaMateriais WHERE sama_nr_Requisicao = '" & CStr(XLL_NUMRM) & "'"
        SubQOpenRecordset XLO_EXISTE, XLT_SQL, Estatico
        If Not XLO_EXISTE.EOF Then
            XLB_EXISTE = False
        End If
        XLO_EXISTE.Close
        XLT_SQL = "SELECT * FROM EntradaMateriais WHERE enma_nr_Requisicao = '" & CStr(XLL_NUMRM) & "'"
        SubQOpenRecordset XLO_EXISTE, XLT_SQL, Estatico
        If Not XLO_EXISTE.EOF Then
            XLB_EXISTE = False
        End If
        XLO_EXISTE.Close
    Loop
    FunChecarNumRM = XLL_NUMRM
End Function

Public Function funChecaSaldo(XLT_TIPO As String, _
                              XLD_DATALIMITE As Date, _
                              XLD_DATAMOVIMENTO As Date, _
                              XLT_CODALMOXARIFADO As String, _
                              XLL_CHAVE As Long, _
                              XLT_CODMENSAGEM As String, _
                              XLT_DESCMENSAGEM As String, _
                              XLT_UNIDADE As String, _
                              XLL_CODMATERIAL As Long, _
                              XLF_QTDNORMAL As Double, _
                              XLF_QTDDOADO As Double, _
                              XLF_QTDCONSIGNADO As Double) As Boolean
    'XLT_TIPO = "E" - calcula saldo sem Entrada, para verificar se tem saldo suficiente na data de origem
    '         = "S" - calcula saldo com saida, para verificar se tem saldo suficiente na data de saída atual
    '         = "*_" - NÃO CONSIDERA O VALOR PARA CALCULO DE SALDO
    Dim XLO_SALDO       As Object
    Dim XLF_SALDON      As Double
    Dim XLF_SALDOD      As Double
    Dim XLF_SALDOC      As Double
    Dim XLF_QTDN        As Double
    Dim XLF_QTDD        As Double
    Dim XLF_QTDC        As Double
    Dim XLT_MENS As String
    Dim XLB_PRIMEIRO As Boolean
    Dim XLT_CODTIPOMOVIMENTO As String
    
    If XLT_TIPO = "E" Or XLT_TIPO = "*E" Then
        XLT_CODTIPOMOVIMENTO = "'E" & CStr(XLL_CHAVE) & "'"
    ElseIf XLT_TIPO = "S" Or XLT_TIPO = "*S" Then
        XLT_CODTIPOMOVIMENTO = "'S" & CStr(XLL_CHAVE) & "'"
    End If
    
    funChecaSaldo = False
    XLB_PRIMEIRO = True
    XLF_QTDN = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                    XLT_UNIDADE, XLF_QTDNORMAL)
    XLF_QTDD = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                    XLT_UNIDADE, XLF_QTDDOADO)
    XLF_QTDC = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                    XLT_UNIDADE, XLF_QTDCONSIGNADO)
    
    'Achar saldo na data inicio do controle
    
'    XGT_SQL = "SELECT " & _
'                "isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0) as SaldoTotal, " & _
'                "isnull(sum(case tipo WHEN 'E' THEN " & _
'                              "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
'                           "WHEN 'S' THEN " & _
'                              "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                           "END),0) as SaldoNormal, " & _
'                "isnull(sum(case tipo WHEN 'E' THEN " & _
'                              "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
'                           "WHEN 'S' THEN " & _
'                              "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                           "END),0) as SaldoDoado, " & _
'                "isnull(sum(case tipo WHEN 'E' THEN " & _
'                              "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
'                           "WHEN 'S' THEN " & _
'                              "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                           "END),0) as SaldoConsignado " & _
'              "FROM ConsESTSaldoData " & _
'              "WHERE cere_cd_pcr = '" & XLT_CODALMOXARIFADO & "' AND " & _
'                    "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
'                    "Movimento <= " & FunNuloData(XLD_DATALIMITE, NomeSgbd) & " AND " & _
'                    "CodTipoMovimento <> " & XLT_CODTIPOMOVIMENTO
    
    XGT_SQL = "SELECT " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0)) as SaldoTotal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoNormal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoDoado, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoConsignado " & _
          "FROM ConsESTSaldoData " & _
              "WHERE cere_cd_pcr = '" & XLT_CODALMOXARIFADO & "' AND " & _
                    "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
                    "Movimento <= " & FunNuloData(XLD_DATALIMITE, NomeSgbd) & " AND " & _
                    "CodTipoMovimento <> " & XLT_CODTIPOMOVIMENTO
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
    'XLF_SALDO = XLO_SALDO!Saldototal
    XLF_SALDON = XLO_SALDO!SaldoNormal
    XLF_SALDOD = XLO_SALDO!SaldoDoado
    XLF_SALDOC = XLO_SALDO!SaldoConsignado
    
    'Quando for inserção XLL_CHAVE tem que ser = -1
    'VERIFICAR DIARIAMENTE QUAL É O MENOR SALDO
    
    XGT_SQL = "SELECT Movimento, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0)) as SaldoTotal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoNormal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoDoado, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoConsignado " & _
          "FROM ConsESTSaldoData " & _
          "WHERE cere_cd_pcr = '" & XLT_CODALMOXARIFADO & "' AND " & _
                "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
                "Movimento > " & FunNuloData(XLD_DATALIMITE, NomeSgbd) & " AND " & _
                "CodTipoMovimento <> " & XLT_CODTIPOMOVIMENTO & " " & _
          "GROUP BY Movimento " & _
          "ORDER BY Movimento "
    

'    XGT_SQL = "SELECT Movimento, " & _
'                 "isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0) as SaldoTotal, " & _
'                 "isnull(sum(case tipo WHEN 'E' THEN " & _
'                                "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
'                               "WHEN 'S' THEN " & _
'                                "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                               "END),0) as SaldoNormal, " & _
'                 "isnull(sum(case tipo WHEN 'E' THEN " & _
'                                "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
'                               "WHEN 'S' THEN " & _
'                                "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                               "END),0) as SaldoDoado, " & _
'                 "isnull(sum(case tipo WHEN 'E' THEN " & _
'                                "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
'                               "WHEN 'S' THEN " & _
'                                "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
'                               "END),0) as SaldoConsignado " & _
'              "FROM ConsESTSaldoData " & _
'              "WHERE cere_cd_pcr = '" & XLT_CODALMOXARIFADO & "' AND " & _
'                    "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
'                    "Movimento > " & FunNuloData(XLD_DATALIMITE, NomeSgbd) & " AND " & _
'                    "CodTipoMovimento <> " & XLT_CODTIPOMOVIMENTO & " " & _
'              "GROUP BY Movimento " & _
'              "ORDER BY Movimento "
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
    If XLO_SALDO.EOF And XLT_TIPO = "S" Then
        XLF_SALDON = XLF_SALDON - XLF_QTDN
        XLF_SALDOD = XLF_SALDOD - XLF_QTDD
        XLF_SALDOC = XLF_SALDOC - XLF_QTDC
        If XLF_SALDON < 0 Or XLF_SALDOD < 0 Or XLF_SALDOC < 0 Then
            MsgBox "O Material abaixo não possui saldo implantado para este Movimento." & _
            Chr(10) & "Código...: " & XLT_CODMENSAGEM & _
            Chr(10) & "Descrição: " & XLT_DESCMENSAGEM & "" _
            , vbCritical, "ATENÇÃO"
            funChecaSaldo = True
            Exit Function
        End If
    ElseIf Not XLO_SALDO.EOF Then
        XLO_SALDO.MoveFirst
        'Checar se antes do primeiro lançamento o saldo já não era negativo
        If (XLD_DATAMOVIMENTO < XLO_SALDO!Movimento) And XLT_TIPO = "S" Then
            XLF_SALDON = XLF_SALDON - XLF_QTDN
            XLF_SALDOD = XLF_SALDOD - XLF_QTDD
            XLF_SALDOC = XLF_SALDOC - XLF_QTDC
            If XLF_SALDON < 0 Or XLF_SALDOD < 0 Or XLF_SALDOC < 0 Then
                MsgBox "O Material abaixo não possui saldo implantado para este Movimento." & _
                Chr(10) & "Código...: " & XLT_CODMENSAGEM & _
                Chr(10) & "Descrição: " & XLT_DESCMENSAGEM & "" _
                , vbCritical, "ATENÇÃO"
                funChecaSaldo = True
                Exit Function
            End If
            XLF_SALDON = XLF_SALDON + XLF_QTDN
            XLF_SALDOD = XLF_SALDOD + XLF_QTDD
            XLF_SALDOC = XLF_SALDOC + XLF_QTDC
        End If
        'Considerar o valor do Movimento para o calculo do saldo
        If (XLD_DATAMOVIMENTO <= XLO_SALDO!Movimento) Then
            If XLT_TIPO = "E" Then
                XLF_SALDON = XLF_SALDON + XLF_QTDN
                XLF_SALDOD = XLF_SALDOD + XLF_QTDD
                XLF_SALDOC = XLF_SALDOC + XLF_QTDC
            ElseIf XLT_TIPO = "S" Then
                XLF_SALDON = XLF_SALDON - XLF_QTDN
                XLF_SALDOD = XLF_SALDOD - XLF_QTDD
                XLF_SALDOC = XLF_SALDOC - XLF_QTDC
            End If
        End If
        Do While Not XLO_SALDO.EOF
            XLF_SALDON = XLF_SALDON + XLO_SALDO!SaldoNormal.Value
            XLF_SALDOD = XLF_SALDOD + XLO_SALDO!SaldoDoado.Value
            XLF_SALDOC = XLF_SALDOC + XLO_SALDO!SaldoConsignado.Value
'RETIREI DAQUI PORQUE ESTAVA CONSIDERANDO O SALDO DO LANÇAMENTO TANTAS VEZES
'QUANTOS FOSSEM OS LANÇAMENTOS APÓS ELE.
'            'Considerar o valor do Movimento para o calculo do saldo
'            If (XLD_DATAMOVIMENTO <= XLO_SALDO!Movimento) Then
'                If XLT_TIPO = "E" Then
'                    XLF_SALDON = XLF_SALDON + XLF_QTDN
'                    XLF_SALDOD = XLF_SALDOD + XLF_QTDD
'                    XLF_SALDOC = XLF_SALDOC + XLF_QTDC
'                ElseIf XLT_TIPO = "S" Then
'                    XLF_SALDON = XLF_SALDON - XLF_QTDN
'                    XLF_SALDOD = XLF_SALDOD - XLF_QTDD
'                    XLF_SALDOC = XLF_SALDOC - XLF_QTDC
'                End If
'            End If
            If XLF_SALDON < -0.000000000001 Or XLF_SALDOD < 0 Or XLF_SALDOC < 0 Then
                XLT_MENS = ""
                If XLF_SALDON < 0 Then
                    XLT_MENS = "Comprado"
                End If
                If XLF_SALDOD < 0 Then
                    If XLT_MENS = "" Then
                        XLT_MENS = "Doado"
                    Else
                        XLT_MENS = XLT_MENS & ", Doado"
                    End If
                End If
                If XLF_SALDOC < 0 Then
                    If XLT_MENS = "" Then
                        XLT_MENS = "Consignado"
                    Else
                        XLT_MENS = XLT_MENS & " e Consignado"
                    End If
                End If
                MsgBox "O Material abaixo não possui saldo " & XLT_MENS & " em " & CStr(XLO_SALDO!Movimento) & " suficiente para este Movimento." & _
                Chr(10) & Chr(10) & "     Código...: " & XLT_CODMENSAGEM & _
                Chr(10) & "     Descrição: " & XLT_DESCMENSAGEM & "" _
                , vbCritical, "ATENÇÃO"
                funChecaSaldo = True
                Exit Function
            End If
            XLO_SALDO.MoveNext
        Loop
    Else
        'Para dar mensagem de Entradas que tenham o saldo calculado negativo no SQL acima
        If XLD_DATALIMITE = XLD_DATAMOVIMENTO And XLT_TIPO = "E" Then
            XLF_SALDON = XLF_SALDON + XLF_QTDN
            XLF_SALDOD = XLF_SALDOD + XLF_QTDD
            XLF_SALDOC = XLF_SALDOC + XLF_QTDC
        End If
        If (XLF_SALDON * 10000 \ 1) < 0 Or (XLF_SALDOD * 10000 \ 1) < 0 Or (XLF_SALDOC * 10000 \ 1) < 0 Then
            XLT_MENS = ""
            If XLF_SALDON < 0 Then
                XLT_MENS = "Comprado"
            End If
            If XLF_SALDOD < 0 Then
                If XLT_MENS = "" Then
                    XLT_MENS = "Doado"
                Else
                    XLT_MENS = XLT_MENS & ", Doado"
                End If
            End If
            If XLF_SALDOC < 0 Then
                If XLT_MENS = "" Then
                    XLT_MENS = "Consignado"
                Else
                    XLT_MENS = XLT_MENS & " e Consignado"
                End If
            End If
            MsgBox "O Material abaixo não possui saldo " & XLT_MENS & " em " & XLD_DATAMOVIMENTO & " suficiente para este Movimento." & _
            Chr(10) & Chr(10) & "     Código...: " & XLT_CODMENSAGEM & _
            Chr(10) & "     Descrição: " & XLT_DESCMENSAGEM & "" _
            , vbCritical, "ATENÇÃO"
            funChecaSaldo = True
            Exit Function
       End If
   End If
End Function
'RETORNA A CONTA ESTOQUE - NÃO ESTÁ SENDO USADA ESTA FUNÇÃO
Public Function FunContCatANT(XLL_CATEGORIA As Long) As String
''VARIAVEIS
'    Dim XLO_CATEGORIA   As ADODB.Recordset  'CONSULTA
'    Dim XLT_ESTRUTURADO As String           'CODIGO ESTRUTURADO
'    Dim XLI_POSCCAT     As Integer          'POSIÇÃO
'    Dim XLT_GRUPOCAT    As String           'GRUPO DE CATEGORIA
'    Dim XLI_INDICE      As Integer          'INDICE DO LOOP
'
''ABRE CONSULTA
'    XGT_SQL = "SELECT * FROM Categorias WHERE cate_cd_categoria = " & XLL_CATEGORIA
'    SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
'
''SELECIONA CONTA ESTOQUE
'    XLI_POSCCAT = 0
'    For XLI_INDICE = 1 To XGI_PCATEGORIANVFINANCEIRO
'        XLI_POSCCAT = XLI_POSCCAT + 1
'        XLI_POSCCAT = InStr(XLI_POSCCAT, XLO_CATEGORIA.Fields("cate_cd_estruturado"), ".")
'        XLT_GRUPOCAT = Left(XLO_CATEGORIA.Fields("cate_cd_estruturado"), XLI_POSCCAT)
'    Next
'    XLO_CATEGORIA.Close
'
''ABRE CONSULTA
'    XGT_SQL = "SELECT * FROM ConsGencategorias WHERE LEFT(cate_cd_estruturado," & _
'    XLI_POSCCAT & ")='" & XLT_GRUPOCAT & "' AND cate_cd_UltNivel=" & _
'    XGI_PCATEGORIANVFINANCEIRO & " AND empr_cd_empresa=" & PCodEmpresa
'    SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
'
''RETORNA CON A CONTA
'    funContCat = FunNulo(XLO_CATEGORIA.Fields("ctpl_cd_ContaEstoque"))
'    XLO_CATEGORIA.Close
End Function

Public Function FunCotacao(ByVal XLT_DATA As String) As Boolean
    
'PARAMETROS
    'XLT_DATA - DATA DA COTACAO DESEJADA
    
'VARIAVEIS
    Dim XLO_Cotacao     As ADODB.Recordset
    Dim XLT_SQL         As String
    Dim XLT_CodMoeda    As String
    Dim XLT_NomMoeda    As String
    Dim XLT_IndMoeda    As String
    Dim XLB_Cotacao     As Boolean
    Dim XLT_ORDEM       As String
    Dim XLL_MOUSE       As Long
    
    XLT_ORDEM = Ordem
    
'seleciona dados da moeda padrão
    XLT_SQL = "SELECT * FROM Moedas WHERE moed_tx_Padrao='S'"
    SubQOpenRecordset XLO_Cotacao, XLT_SQL, Estatico
    If XLO_Cotacao.EOF Then
        Screen.MousePointer = vbDefault
        MsgBox "Não existe moeda para permitir cadastrar cotações e Notas Fiscais.", vbCritical, "Atenção"
        FunCotacao = False
        Exit Function
    End If
    XLT_CodMoeda = XLO_Cotacao!moed_cd_CodMoeda
    XLT_NomMoeda = XLO_Cotacao!moed_tx_descricao
    XLT_IndMoeda = XLO_Cotacao!moed_tx_indexacao
    XLO_Cotacao.Close
    
'PEGA FORMATO DO MOUSE
    XLL_MOUSE = Screen.MousePointer
    
Inicio_Funcao:
    'seleciona cotacao
    XLB_Cotacao = False
    If XLT_IndMoeda = "M" Then
      XLT_DATA = Format(XLT_DATA, "\01/mm/yy")
    Else
      XLT_DATA = Format(XLT_DATA, "dd/mm/yy")
    End If
    
    XLT_SQL = "SELECT cota_vl_Valor FROM ConsGENCotacaoMoeda " & _
                  "WHERE cota_dt_DataCotacao =" & FunNuloData(XLT_DATA, NomeSgbd) & _
                  " AND moed_cd_CodMoeda = " & CStr(XLT_CodMoeda)
    SubQOpenRecordset XLO_Cotacao, XLT_SQL, Estatico
    
    If Not XLO_Cotacao.EOF Then
        XLB_Cotacao = True
    End If

    XLO_Cotacao.Close
    If Not XLB_Cotacao Then
        Screen.MousePointer = vbDefault
        
        If MsgBox("Indexador não esta Atualizado nesta data: " & XLT_DATA & " ,  Deseja Atualizar Agora", _
        vbYesNo + vbDefaultButton1 + vbInformation, "COTAÇÃO") = vbYes Then
            XFormulario = "TelaEntradaMateriais"
            TelaCotacoes.LblChave.Caption = CStr(XLT_CodMoeda)
            TelaCotacoes.LblData.Caption = XLT_DATA
            TelaCotacoes.Show 1
            Screen.MousePointer = vbHourglass
            GoTo Inicio_Funcao
        Else
            Screen.MousePointer = vbDefault
            MsgBox "Sem a Cotação atualizada, não é possível Efetuar Calculo de Custo Médio", vbCritical, "Atenção"
        End If
    Else
        Screen.MousePointer = XLL_MOUSE
    End If
    
    Set XLO_Cotacao = Nothing
    Ordem = XLT_ORDEM
    FunCotacao = XLB_Cotacao
    
    
End Function
'VERIFICA SE UNIDADE É UNIDADE DE CONTROLE PADRAO
Public Function funUnidContrPadrao(XLL_CODMATERIAL As Long, _
                                   XLT_UnidadeFornecimento As String) As Boolean
    
    Dim XLO_UNIDADE As Object
    
    XGT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & _
              XLL_CODMATERIAL
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    XLO_UNIDADE.Filter = "unfo_bl_UnidadePadrao='S'"
    
    If XLO_UNIDADE!unfo_cd_UnidadeFornecimento = XLT_UnidadeFornecimento Then
        funUnidContrPadrao = True
    Else
        funUnidContrPadrao = False
    End If
    XLO_UNIDADE.Close
End Function


'VERIFICA SE UNIDADE UTILIZADA É UNIDADE PADRAO
Public Function funUnidFornPadrao(XLL_CODMATERIAL As Long, _
                                  XLT_UnidadeFornecimento As String) As Boolean
    
    Dim XLO_UNIDADE As Object
    
    XGT_SQL = "SELECT * FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & _
              XLL_CODMATERIAL
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    XLO_UNIDADE.Filter = "unfo_bl_UnidadeFornecimento='S'"
    If XLO_UNIDADE!unfo_cd_UnidadeFornecimento = XLT_UnidadeFornecimento Then
        funUnidFornPadrao = True
    Else
        funUnidFornPadrao = False
    End If
    XLO_UNIDADE.Close
End Function

'Efetua calculo de custo medio e atualização de saldo, quando da entrada do material - INCLUSAO
Public Sub SubInclusaoSalCMEntrada(XLT_TIPONOTA As String, _
                                   XLF_VLMERCADORIA As Double, _
                                   XLB_CHFRETE As Boolean, _
                                   XLF_VLFRETE As Double, _
                                   XLF_VLFRETEFOB As Double, _
                                   XLF_VLSEGURO As Double, _
                                   XLF_VLOUTRASDESPESAS As Double, _
                                   XLF_VLDESCONTOS As Double, _
                                   XLF_VLIPINOTA As Double, _
                                   VLX_ITENS As XArray, _
                                   XLT_ALMOXARIFADO As String, _
                                   XLD_DTMOVIMENTO As Date)

'PARAMETROS
    'XLT_TIPONOTA               QUAL O TIPO DA NOTA FISCAL NO CASE DE ENTRADA (1-ENTRADA NORMAL, 6-APL)
    'XLF_VLMERCADORIA           ARMAZENA VALOR DA MERCADORIA NA NOTA
    'XLB_CHFRETE                ARMAZENA TIPO DO FRETE = OPCAO DE FRETE NORMAL E FRETE FOB
    'XLF_VLFRETE                ARMAZENA VALOR DO FRETE NORMAL
    'XLF_VLFRETEFOB             ARMAZENA VALOR DO FRETE FOB
    'XLF_VLSEGURO               ARMAZENA VALOR DO SEGURO
    'XLF_VLOUTRASDESPESAS       ARMAZENA VALOR DE OUTRAS DEPESAS
    'XLF_VLDESCONTOS            ARMAZENA VALOR DE DESCONTOS
    'XLF_VLIPINOTA              ARMAZENA VALOR DO TOTAL DO IPI NA NOTA
    'VLX_ITENS                  ARRAY QUE ARMAZENA OS ITENS DA NOTA
    'XLT_ALMOXARIFADO           CODIGO DO ALMOXARIFADO
    'XLD_DTMOVIMENTO            DATA DO MOVIMENTO
    
'VARIAVEIS
    Dim XLT_TPDOCUMENTO As String       'ARMAZENA O TIPO DE DOCUMENTO: 1 - entrada Normal, 6- apl
    Dim XLF_INDEXADOR As Double         'ARMAZENA VALOR DO IONDEXADOR
    Dim XLF_VLNOTAIPI As Double         'ARMAZENA VALOR DA NOTA + VALOR DO IPI
    Dim XLF_VLTOTNOTA As Double         'ARMAZENA VALOR TOTAL DA NOTA
    Dim XLL_CODITEM As Long             'ARMAZENA CODIGO DO ITEM
    Dim XLT_UNFORNECIME As String       'ARMAZENA A UN. FORNECIMENTO
    Dim XLF_VLQTITEMMOV As Double       'ARMAZENA VALOR QUANT. DO ITEM NO MOVIMENTO
    Dim XLF_VLUNITEMMOV As Double       'ARMAZENA VALOR UNITARIO DO ITEM NO MOVIMENTO EM MOEDA NACIONAL
    Dim XLF_VLIPITEMMOV As Double       'ARMAZENA O PERC DE IPI DO ITEM NO MOVIMENTO
    Dim XLT_NATITEM As String           'ARMAZENA A NATUREZA DO ITEM
    Dim XLF_VLITEMMOV As Double         'ARMAZENA VALOR TOTAL DO ITEM NO MOVIMENTO
    Dim XLF_PCITEMMOV As Double         'ARMAZENA PERCENTUAL DE COMPROMETIMENTO DO ITEM NA NOTA
    Dim XLF_VLUNITITEM As Double        'ARMAZENA O VALOR UNITARIO TOTAL DO ITEM NA MOEDA NACIONAL
    Dim XLF_VLUNITITEMIND As Double     'ARMAZENA VALOR UNITARIO DO ITEM NO INDEXADOR
    Dim XLF_SLCOMPRADO As Double        'ARMAZENA SALDO COMPRADO
    Dim XLF_SLDOACAO As Double          'ARMAZENA SALDO DOACAO
    Dim XLF_SLCONSIGNACAO As Double     'ARMAZENA SALDO CONSIGNACAO
    Dim XLF_CMNACIONAL As Double        'ARMAZENA CUSTO MEDIO NACIONAL
    Dim XLF_CMINDEXADO As Double        'ARMAZENA CUSTO MEDIO INDEXADO
    Dim XLF_SALDOMATERIAL As Double     'ARMAZENA SALDO MATERIAL ATUAL
    Dim XLF_CUSTOMEDION As Double       'ARMAZENA CUSTO MEDIO NACIONAL ATUAL
    Dim XLF_CUSTOMEDIOI As Double       'ARMAZENA CUSTO MEDIO INDEXADO ATUAL
    Dim XLB_CUSTOMEDIO As Boolean       'ARMAZENA SE VAI OU NÃO ATUALIZAR CUSTO MEDIO

'VARIAVEIS OBJETO
    Dim XLO_SALDO As ADODB.Recordset        'QUERY DE ATUALIZAÇÃO DE SALDO
    Dim XLO_CUSTOMEDIO As ADODB.Recordset   'QUERY PARA PEGAR O CUSTO MÉDIO
    Dim XLO_MOVIMENTOS As ADODB.Recordset   'QUERY COM MOVIMENTO DE MATERIAIS
                
'SELECIONA O TIPO DA ENTRADA
    XLT_TPDOCUMENTO = XLT_TIPONOTA
            
'SELECIONA O VALOR DA COTAÇÃO DA MOEDA
    XLF_INDEXADOR = FunCotacaoMoedaPadrao(FunNuloData(CStr(XLD_DTMOVIMENTO), NomeSgbd), True)

'CALCULO DO VL MERC + VL IPI DA NOTA
    XLF_VLNOTAIPI = XLF_VLMERCADORIA + XLF_VLIPINOTA

'CALCULO DO VALOR TOTAL DA NOTA
    If XLB_CHFRETE = True Then     'FRETE NORMAL
        XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETE + _
                         XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                         XLF_VLIPINOTA) - XLF_VLDESCONTOS
    Else                            'FRETE FOB
        XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETEFOB + _
                         XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                         XLF_VLIPINOTA) - XLF_VLDESCONTOS
    End If

'ABRE QUERY DE SALDO DO MATERIAL e CUSTO MEDIO NO ALMOXARIFADO SELECIONADO
'O CUSTO MÉDIO É IGUAL EM TODOS OS ALMOXARIFADOS
    XGT_SQL = "SELECT mate_cd_Reduzido, slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
              " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
              " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
              XLT_ALMOXARIFADO & "'"
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico

'ABRE QUERY DE SALDO GERAL
        XGT_SQL = "SELECT mate_cd_Reduzido, empr_cd_Empresa, SUM(slma_vl_SaldoNormal) AS SaldCompra, " & _
                  "       SUM(slma_vl_SaldoDoacao) as SaldDoado " & _
                  "FROM SaldoMateriais LEFT OUTER JOIN CentroResultados " & _
                  "       ON SaldoMateriais.cere_cd_Pcr = CentroResultados.cere_cd_Pcr " & _
                  "WHERE empr_cd_empresa = " & PCodEmpresa & " " & _
                  "GROUP BY mate_cd_Reduzido, empr_cd_Empresa "
    SubQOpenRecordset XLO_CUSTOMEDIO, XGT_SQL, Estatico

'INICIA ROTINA DE CALCULO
'    Conexao.BeginTrans
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        If VLX_ITENS(XGI_INDICE, 10) <> "E" Then
            XLL_CODITEM = VLX_ITENS(XGI_INDICE, 9)      'CODIGO DO MATERIAL
            XLT_UNFORNECIME = VLX_ITENS(XGI_INDICE, 3)  'UN FORNECIMENTO
            XLF_VLQTITEMMOV = VLX_ITENS(XGI_INDICE, 4)  'QUANTIDADE
            XLF_VLUNITEMMOV = VLX_ITENS(XGI_INDICE, 5)  'VALOR UNITARIO NO MOVIMENTO
            XLF_VLIPITEMMOV = VLX_ITENS(XGI_INDICE, 11) 'PERCENTUAL DO IPI
            XLT_NATITEM = VLX_ITENS(XGI_INDICE, 14)     'NATUREZA DO ITEM
            

            ' CALCULOS
            ' --------------------------------------
            
            ' CALCULA O VALOR TOTAL DO ITEM + IPI
            ' ValorTotalItem = (QtdeItemMov * ValorUnitárioItem) + (QtdeItemMov * ValorUnitárioItem * PercIPIItem / 100)
            XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) * _
                            (XLF_VLIPITEMMOV / 100))
                            
            ' CALCULA O PERCENTUAL DO VALOR DO ITEM SOBRE O VALOR DA NOTA (AMBOS COM IPI)
            XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
            
            ' RECALCULA O VALOR UNITÁRIO DO ITEM PROPORCIONAL AO VALOR DA NOTA (C/IMPOSTOS, FRETE, ...)
            ' ValorUnitarioCalculado = (ValorTotalNota * PercentualValorItemNaNota / QtdeItemMov)
            XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
                        
            ' CONVERTE QUANTIDADE DA UNIDADE DE FORNECIMENTO PARA UNIDADE DE CONTROLE PADRÃO
            ' QtdeUnidadePadrão = (QtdeItemMov * UnidadePadrão)
            XLF_VLQTITEMMOV = FunConverteUnContrPadrao(XLL_CODITEM, XLT_UNFORNECIME, XLF_VLQTITEMMOV)

            ' RECALCULA O VALOR UNITARIO EM FUNÇÃO DA DIVISÃO DA QUANTIDADE DO ITEM PELO FATOR DA UNIDADE DE CONTROLE PADRÃO
            ' ValorUnitarioCalculado = ValorUnitarioCalculado * (QtdeItemMov / QtdeUnidadePadrão)
            XLF_VLUNITITEM = XLF_VLUNITITEM * (VLX_ITENS(XGI_INDICE, 4) / XLF_VLQTITEMMOV)

            ' ATUALIZA VALOR UNITARIO INDEXADO
            XLF_VLUNITITEMIND = XLF_VLUNITITEM / XLF_INDEXADOR

            ' PEGA INFORMAÇÕES DO SALDO NO ALMOXARIFADO
            XLO_SALDO.Close
            XLO_SALDO.Open
            XLO_SALDO.Filter = "(mate_cd_Reduzido=" & XLL_CODITEM & ")"
            XLF_SLCOMPRADO = FunNuloVal(XLO_SALDO!slma_vl_SaldoNormal)
            XLF_SLDOACAO = FunNuloVal(XLO_SALDO!slma_vl_SaldoDoacao)
            XLF_SLCONSIGNACAO = FunNuloVal(XLO_SALDO!slma_vl_SaldoConsignacao)
            XLF_CMNACIONAL = FunNuloVal(XLO_SALDO!slma_vl_CustoMedioNacional)
            XLF_CMINDEXADO = FunNuloVal(XLO_SALDO!slma_vl_CustoMedioIndexado)

            ' PEGA INFORMAÇÕES DE SALDO GERAL E CUSTO MEDIO
            XLO_CUSTOMEDIO.Close
            XLO_CUSTOMEDIO.Open
            XLO_CUSTOMEDIO.Filter = "(mate_cd_Reduzido=" & XLL_CODITEM & ")"
            XLF_SALDOMATERIAL = CDbl(FunNuloVal(XLO_CUSTOMEDIO!SaldCompra)) + CDbl(FunNuloVal(XLO_CUSTOMEDIO!SaldDoado))

'            ' CALCULA CUSTO MÉDIO
'            If XLT_TIPONOTA = "1" Then 'Entrada Normal
'                If (XLF_SALDOMATERIAL <= 0) Then
'                    XLF_CUSTOMEDION = XLF_VLUNITITEM / XLF_VLQTITEMMOV
'                Else
'                    XLF_CUSTOMEDION = ((XLF_VLQTITEMMOV * XLF_VLUNITITEM) + _
'                                       (XLF_SALDOMATERIAL * XLF_CMNACIONAL)) / _
'                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
'
'                    If (XLF_SALDOMATERIAL <= 0) Then
'                        XLF_CUSTOMEDIOI = XLF_VLUNITITEMIND / XLF_VLQTITEMMOV
'                    Else
'                        XLF_CUSTOMEDIOI = ((XLF_VLQTITEMMOV * XLF_VLUNITITEMIND) + _
'                                           (XLF_SALDOMATERIAL * XLF_CMINDEXADO)) / _
'                                           (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
'                    End If
'
'                End If
'
'            Else
'                XLF_CUSTOMEDION = XLF_VLUNITITEM
'                XLF_CUSTOMEDIOI = XLF_VLUNITITEMIND
'            End If

            ' CALCULA CUSTO MÉDIO - Revisto em 27/01/2023 p/Paulo Garcia (paulo@interativabr.com)
            ' CustoMedio = ((QtdeItemMov * ValorUnitarioCalculado) + (QtdeSaldoAnterior * CustoMedioAnterior)) / (QtdeItemMov + QtdeSaldoAnterior)
            If (XLT_TIPONOTA = "1" And XLF_SALDOMATERIAL > 0) Then
                
                    XLF_CUSTOMEDION = ((XLF_VLQTITEMMOV * XLF_VLUNITITEM) + _
                                       (XLF_SALDOMATERIAL * XLF_CMNACIONAL)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
                                       
                    XLF_CUSTOMEDIOI = ((XLF_VLQTITEMMOV * XLF_VLUNITITEMIND) + _
                                       (XLF_SALDOMATERIAL * XLF_CMINDEXADO)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)

            Else
                XLF_CUSTOMEDION = XLF_VLUNITITEM
                XLF_CUSTOMEDIOI = XLF_VLUNITITEMIND
            End If

            ' GRAVAÇÃO DE SALDO
            XGT_SQL = "UPDATE SaldoMateriais SET "
            Select Case XLT_NATITEM
                Case "N"      'COMPRADO
                    XGT_SQL = XGT_SQL & "slma_vl_SaldoNormal = " & _
                              FunTrataFloat(FunNuloVal(XLO_SALDO!slma_vl_SaldoNormal) + XLF_VLQTITEMMOV)
                Case "D"      'DOADO
                    XGT_SQL = XGT_SQL & "slma_vl_SaldoDoacao = " & _
                              FunTrataFloat(FunNuloVal(XLO_SALDO!slma_vl_SaldoDoacao) + XLF_VLQTITEMMOV)
                Case "C"      'CONSIGNADO
                    XGT_SQL = XGT_SQL & "slma_vl_SaldoConsignacao = " & _
                              FunTrataFloat(FunNuloVal(XLO_SALDO!slma_vl_SaldoConsignacao) + XLF_VLQTITEMMOV)
            End Select
            XGT_SQL = XGT_SQL & " WHERE cere_cd_Pcr='" & XLT_ALMOXARIFADO & "' AND mate_cd_Reduzido=" & XLL_CODITEM
            Conexao.Execute XGT_SQL

            'GRAVAÇÃO DE CUSTO MÉDIO
            XLB_CUSTOMEDIO = False
            XGT_SQL = "UPDATE  ConsESTSaldoMateriaisEMP SET "
            If (XLT_TPDOCUMENTO = "1" Or XLF_CMNACIONAL = 0) Or (XLT_TPDOCUMENTO = "0" And XLF_SLCOMPRADO = 0 And XLF_SLDOACAO = 0 And XLF_SLCONSIGNACAO = 0) Then
                XGT_SQL = XGT_SQL & _
                          "  slma_vl_CustoMedioNacional = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDION, 4)) & _
                          ", slma_vl_CustoMedioIndexado = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDIOI, 4))
                XLB_CUSTOMEDIO = True
            End If
            XGT_SQL = XGT_SQL & " WHERE empr_cd_empresa = " & PCodEmpresa & " AND mate_cd_Reduzido=" & XLL_CODITEM
            If XLB_CUSTOMEDIO Then
                Conexao.Execute XGT_SQL
            End If
        End If
    Next
End Sub


' Subrotina não chamada ???
Public Sub SubSaldoCMTotalTemp(VLX_ITENS As XArray, XLB_RECALCULACONSUMO As Boolean, XLD_DATANF As Date)

'PARAMETROS
    'VLX_ITENS             VETOR DE ITENS DE MATERIAL A SEREM PROCESSADOS
    'XLD_DATANF            DATA DA NOVA NOTA QUE ESTÁ SENDO INSERIDA
    
'VARIAVEIS
    Dim XLT_SQL                 As String           'ARMAZENA QUEREIS LOCAIS
    Dim XLT_LISTAMATERIAL       As String           'ARMAZENA A LISTA DE MATERIAIS UTLIZADOS
    Dim XLT_ALMOXARIFADO        As String           'CODIGO DO ALMOXARIFADO
    Dim XLL_CODMOVIMENTO        As Long             'CODIGO DO MOVIMENTO
    Dim XLL_CODITEM             As Long             'CODIGO DO ITEM DO MOVIMENTO
    Dim XLL_CODMATERIAL         As Long             'ARMAZENA DO MATERIAL
    Dim XLT_DTMOVIMENTO         As String           'ARMAZENA DATA DO MOVIMENTO
    Dim XLT_TPMOVIMENTO         As String           'ARMAZENA TIPO DO MOVIMENTO: "E" entrada, "S" Saida
    Dim XLT_TPDOCUMENTO         As String           'ARMAZENA O TIPO DE DOCUMENTO: 1- Compra, 2-doação, 3-consginacao, 4-Devolução Centro de Custo, 5-Transferência, 0-Ajuste Inventário
    Dim XLF_VLMERCADORIA        As Double           'ARMAZENA VALOR DA MERCADORIA NA NOTA
    Dim XLB_CHFRETE             As Boolean          'ARMAZENA TIPO DO FRETE = OPCAO DE FRETE NORMAL E FRETE FOB
    Dim XLF_VLFRETE             As Double           'ARMAZENA VALOR DO FRETE NORMAL
    Dim XLF_VLFRETEFOB          As Double           'ARMAZENA VALOR DO FRETE FOB
    Dim XLF_VLSEGURO            As Double           'ARMAZENA VALOR DO SEGURO
    Dim XLF_VLOUTRASDESPESAS    As Double           'ARMAZENA VALOR DE OUTRAS DEPESAS
    Dim XLF_VLDESCONTOS         As Double           'ARMAZENA VALOR DE DESCONTOS
    Dim XLF_VLIPINOTA           As Double           'ARMAZENA VALOR DO TOTAL DO IPI NA NOTA
    Dim XLF_INDEXADOR           As Double           'ARMAZENA VALOR DO IONDEXADOR
    Dim XLF_VLNOTAIPI           As Double           'ARMAZENA VALOR DA NOTA + VALOR DO IPI
    Dim XLF_VLTOTNOTA           As Double           'ARMAZENA VALOR TOTAL DA NOTA
    Dim XLB_PRIMSALDO           As Boolean          'ARMAZENA SE É O PRIMEIRO CALCULO DO SALDO E CM
    Dim XLT_NATITEM             As String           'ARMAZENA A NATUREZA DO ITEM
    Dim XLT_UNFORNECIME         As String           'ARMAZENA A UN DE FORNECIMENTO
    Dim XLF_VLQTITEMMOV         As Double           'ARMAZENA VALOR QUANT. DO ITEM NO MOVIMENTO
    Dim XLF_VLUNITEMMOV         As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO MOVIMENTO EM MOEDA NACIONAL
    Dim XLF_VLIPITEMMOV         As Double           'ARMAZENA O PERC DE IPI DO ITEM NO MOVIMENTO
    Dim XLL_CODSAIDA            As Long             'CODIGO DO MOVIMENTO NO ITEN DE SAIDA
    Dim XLF_VLITEMMOV           As Double           'ARMAZENA VALOR TOTAL DO ITEM NO MOVIMENTO
    Dim XLF_PCITEMMOV           As Double           'ARMAZENA PERCENTUAL DE COMPROMETIMENTO DO ITEM NA NOTA
    Dim XLF_VLUNITITEM          As Double           'ARMAZENA O VALOR UNITARIO TOTAL DO ITEM NA MOEDA NACIONAL
    Dim XLF_VLUNITITEMIND       As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO INDEXADOR
    'Dim XLF_SLNORMAL            As Double           'ARMAZENA SALDO NORMAL
    'Dim XLF_SLDOACAO            As Double           'ARMAZENA SALDO DOACAO
    'Dim XLF_SLCONSIGNACAO       As Double           'ARMAZENA SALDO CONSIGNACAO
    Dim XLF_CMNACIONAL          As Double           'ARMAZENA CUSTO MEDIO NACIONAL
    Dim XLF_CMINDEXADO          As Double           'ARMAZENA CUSTO MEDIO INDEXADO
    Dim XLF_SALDOMATERIAL       As Double           'ARMAZENA SALDO MATERIAL ATUAL
    Dim XLF_VLSLNORMALATUAL     As Double           'ARMAZENA O SALDO ATUAL NORMAL
    Dim XLF_VLSLDOACAOATUAL     As Double           'ARMAZENA O SALDO ATUAL DOACAO
    Dim XLF_VLSLCONSIGATUAL     As Double           'ARMAZENA O SALDO ATUAL CONSIGNACAO
    Dim XLF_CUSTOMEDION         As Double           'ARMAZENA CUSTO MEDIO NACIONAL ATUAL
    Dim XLF_CUSTOMEDIOI         As Double           'ARMAZENA CUSTO MEDIO INDEXADO ATUAL
    Dim XLB_CUSTOMEDIO          As Boolean          'VERIFICA SE ATUALIZA OU NÃO O CUSTO MEDIO
    Dim XLO_CMSALDO             As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM DO ALMOXARIFADO SELECIONADOS
    Dim XLO_SALDO               As ADODB.Recordset  'QUERY PARA PEGAR O SALDO GERAL DO MATERIAL
    Dim XLO_MOVIMENTOS          As ADODB.Recordset  'QUERY COM MOVIMENTO DE MATERIAIS
    Dim XLO_CMANTERIOR          As ADODB.Recordset  'QUERY PARA PEGAR O CUSTO MÉDIO ATÉ UMA DETERMINADA DATA

'FAZER O CM INDEXADO

'PEGA VALOR DA MOEDA
    
    XLF_INDEXADOR = FunCotacaoMoedaPadrao(CStr(Format(XLD_DATANF, "mm/dd/yyyy")), True)
            
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
            
        '1º PARTE DO CALCULO: CONSULTA O CUSTO MEDIO ANTERIOR, CUSTO MEDIO INDEXADO ANTERIOR E SALDO ANTERIOR
        'CUSTO MEDIO ANTERIOR
        'CUSTO MEDIO INDEXADO ANTERIOR
        'SALDO ANTERIOR
        XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', '" & DateTime.DateAdd("d", -1, CDate(Replace(FunNuloData(XLD_DATANF, NomeSgbd), "'", ""))) & "', " & CStr(XLL_CODMATERIAL) & ", " & CStr(PCodEmpresa)
        SubQOpenRecordset XLO_CMANTERIOR, XLT_SQL, Estatico
        If Not XLO_CMANTERIOR.EOF Then
            'CUSTO MÉDIO = ((QTD. ANT * CUSTO UNIT ANT) + (QTD COMPRADA * CUSTO UNIT NOVO)) / QTD TOTAL ANT + QTD NOVA
            'CONSIDERAMOS COMO QTDCOMPRADA E CUSTO UNIT NOVO, A ÚLTIMA NOTA ANTES DA NOVA, POIS O CUSTO MÉDIO DA NOVA SERÁ
            'CALCULADO DEPOIS. O CUSTO MÉDIO ENCONTRADO É AQUELE ANTES DA ENTRADA DA NOVA NOTA
            XLF_CMNACIONAL = CDbl(XLO_CMANTERIOR!CustoMedio)
            XLF_CMINDEXADO = CDbl(XLO_CMANTERIOR!CustoMedio) / FunCotacaoMoedaPadrao(CStr(Format(XLD_DATANF, "mm/dd/yyyy")), True)
            XLF_SALDOMATERIAL = CDbl(XLO_CMANTERIOR!saldo)
        Else
            XLF_CMNACIONAL = 0
            XLF_CMINDEXADO = 0
            XLF_SALDOMATERIAL = 0
        End If
        XLO_CMANTERIOR.Close
        Set XLO_CMANTERIOR = Nothing
        
        '=========================================================================================================================================================
        '2º PARTE  DO CALCULO: CONSULTA O CUSTO MEDIO ATUAL
        'XLT_SQL = "EXEC sp_CalculaCustoMedio '" & FunNuloData(XLD_DATANF, NomeSgbd) & "', '" & Format("dd/MM/YYYY", DateTime.Now) & "', " & CStr(XLL_CODMATERIAL) & ", " & PCodEmpresa & ", " & CStr(XLF_CMNACIONAL) & ", " & CStr(XLF_CMINDEXADO) & ", " & CStr(XLF_SALDOMATERIAL)

        'ABRE CONSULTA APENAS COM AS ENTRADAS E SAIDAS DO MATERIAL, POSTERIOR À DATA DA NOVA NOTA
        XLT_SQL = "SELECT * FROM ConsESTEntradaSaidas " & _
                    " WHERE empr_cd_empresa= " & CStr(PCodEmpresa) & " " & _
                    " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                    " AND Movimento >= " & FunNuloData(XLD_DATANF, NomeSgbd) & " " & _
                    " ORDER BY CodMaterial, Movimento, CodMovimento"
                    
        SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico

'CALCULO SALDO DOS MATERIAIS QUE NÃO FORAM EXCLUIDOS
        If Not XLO_MOVIMENTOS.EOF Then
            XLL_CODMATERIAL = 0
            Do While Not XLO_MOVIMENTOS.EOF
        
'PEGA INFORMAÇÕES DO MOVIMENTO - NOTA
                XLT_ALMOXARIFADO = FunNulo(XLO_MOVIMENTOS.Fields("CrEntrada"))
                XLL_CODMOVIMENTO = FunNuloVal(XLO_MOVIMENTOS.Fields("CodOrdem"))
                XLL_CODITEM = FunNulo(XLO_MOVIMENTOS.Fields("CodItem"))
                XLT_DTMOVIMENTO = FunNuloData(XLO_MOVIMENTOS.Fields("Movimento"), NomeSgbd)
                XLT_TPMOVIMENTO = FunNulo(XLO_MOVIMENTOS.Fields("Situacao"))
                XLT_TPDOCUMENTO = FunNulo(XLO_MOVIMENTOS.Fields("TipoDocumento"))
                XLF_VLMERCADORIA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlMercadoria"))
                If FunNulo(XLO_MOVIMENTOS.Fields("ChFrete")) = "S" Then
                    XLB_CHFRETE = True
                    XLF_VLFRETE = 0
                    XLF_VLFRETEFOB = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFreteFob"))
                Else
                    XLB_CHFRETE = False
                    XLF_VLFRETE = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFrete"))
                    XLF_VLFRETEFOB = 0
                End If
                XLF_VLSEGURO = FunNuloVal(XLO_MOVIMENTOS.Fields("VlSeguro"))
                XLF_VLOUTRASDESPESAS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlOutras"))
                XLF_VLDESCONTOS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlDescontos"))
                XLF_VLIPINOTA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlIpiNota"))
                
'PEGA VALOR DA MOEDA
                XLF_INDEXADOR = FunCotacaoMoedaPadrao(XLT_DTMOVIMENTO, True)
                
'CALCULA VL MERCADORIA + VL IPI NOTA
                XLF_VLNOTAIPI = XLF_VLMERCADORIA + XLF_VLIPINOTA
                        
'CALCULO VL TOTAL DA NOTA: (VL MERC + VL FRETE + VL SEGURO + VL OUTR. + VL IPI ) - VL DESC
                If Not XLB_CHFRETE Then 'FRETE NORMAL
                    XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETE + _
                                     XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                                     XLF_VLIPINOTA) - XLF_VLDESCONTOS
                    
                Else                    'FRETE FOB
                    XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETEFOB + _
                                     XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                                     XLF_VLIPINOTA) - XLF_VLDESCONTOS
                End If
        
'PEGA INFORMAÇÕES SOBRE O ITEM
                If XLL_CODMATERIAL <> XLO_MOVIMENTOS.Fields("CodMaterial") Then
                    XLB_PRIMSALDO = True
                    XLL_CODMATERIAL = XLO_MOVIMENTOS.Fields("CodMaterial")
                Else
                    XLB_PRIMSALDO = False
                End If
        
'NATUREZA
                XLT_NATITEM = FunNulo(XLO_MOVIMENTOS.Fields("NatItem"))
        
'UN FORNECIMENTO
                XLT_UNFORNECIME = FunNulo(XLO_MOVIMENTOS.Fields("UniMaterial"))
        
'QUANTIDADE NA UNID DE CONTROLE
                XLF_VLQTITEMMOV = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                                                           XLT_UNFORNECIME, _
                                                           FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")))
        
'VALOR UNITARIO
                XLF_VLUNITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("VlUnItem")) * (FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")) / XLF_VLQTITEMMOV)
        
'IPI
                XLF_VLIPITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("PcIpi"))
                If XLT_TPMOVIMENTO = "S" Then
                    XLL_CODSAIDA = FunNuloVal(XLO_MOVIMENTOS.Fields("CodItem"))
                End If
        
'CALCULO DE VL UNITARIO
                If XLT_TPMOVIMENTO = "E" Then
                    XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) _
                        * (XLF_VLIPITEMMOV / 100))
                    If XLF_VLNOTAIPI <> 0 Then 'Na exclusão de uma nota da APAE, a variável XLF_VLNOTAIPI veio com 0. Avaliar a causa!
                        XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
                    End If
                    XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
                    If XLF_INDEXADOR > 0 Then
                        XLF_VLUNITITEMIND = XLF_VLUNITITEM / XLF_INDEXADOR
                    Else
                        XLF_VLUNITITEMIND = XLF_VLUNITITEM
                    End If
                End If
        
'PEGA INFORMAÇÕES SOBRE SALDO E CM
                If XLB_PRIMSALDO Then
                    '*****************************************************
                    'ATUALIZANDO OS SALDOS COMPRADO, DOADO E CONSIGNADO ATÉ ESTA DATA (FILTRAR POR CR)
                    XLT_SQL = "SELECT sum(case NatItem when 'N' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoComprado, " & _
                                " sum(case NatItem when 'D' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoDoado, " & _
                                " sum(case NatItem when 'C' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoConsignado " & _
                                " FROM ConsESTEntradaSaidas " & _
                                " WHERE empr_cd_empresa=" & PCodEmpresa & " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                                " AND CrEntrada='" & XLT_ALMOXARIFADO & "' AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & ""
                
                    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
                
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!SaldoComprado)
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!SaldoDoado)
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!SaldoConsignado)
               
                    XLO_CMSALDO.Close
                    Set XLO_CMSALDO = Nothing
               
                    'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMOXARIFADO SELECIONADOS
                    XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                              " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                              " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                             XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
               
                    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Dinamico
                    XLO_CMSALDO!slma_vl_CustoMedioNacional = XLF_CMNACIONAL
                    XLO_CMSALDO!slma_vl_CustoMedioIndexado = XLF_CMINDEXADO
                    XLO_CMSALDO!slma_vl_SaldoNormal = XLF_VLSLNORMALATUAL
                    XLO_CMSALDO!slma_vl_SaldoDoacao = XLF_VLSLDOACAOATUAL
                    XLO_CMSALDO!slma_vl_SaldoConsignacao = XLF_VLSLCONSIGATUAL
               
                    XLO_CMSALDO.Update
               
                    XLO_CMSALDO.Close
                    Set XLO_CMSALDO = Nothing
                
                    '*****************************************************
                End If
                
                
                
'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMORARIFADO SELECIONADOS
                XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                          " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                          " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                          XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                          
                SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
                XLF_CMNACIONAL = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioNacional)
                XLF_CMINDEXADO = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioIndexado)
                
                If XLT_TPDOCUMENTO <> "7" Then
                    If XLT_TPMOVIMENTO = "E" Then
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) + XLF_VLQTITEMMOV
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) + XLF_VLQTITEMMOV
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) + XLF_VLQTITEMMOV
                    Else
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) - XLF_VLQTITEMMOV
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) - XLF_VLQTITEMMOV
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) - XLF_VLQTITEMMOV
                    End If
                Else
                    If XLT_TPMOVIMENTO = "E" Then
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                    Else
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                    End If
                End If
                XLO_CMSALDO.Close
                Set XLO_CMSALDO = Nothing
        

'CASO SEJA UMA ENTRADA, CALCULA O CUSTO MEDIO
'FOI ACRESCENTADO O CALCULO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS
'DE TRANSFERÊNCIA (6) PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
                If XLT_TPMOVIMENTO = "E" And _
                (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then 'Or XLT_TPDOCUMENTO = "5" Or XLT_TPDOCUMENTO = "4") Then
                    XLF_CUSTOMEDION = ((XLF_VLQTITEMMOV * XLF_VLUNITITEM) + _
                                       (XLF_SALDOMATERIAL * XLF_CMNACIONAL)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
                                       
                                       
                    XLF_CUSTOMEDIOI = ((XLF_VLQTITEMMOV * XLF_VLUNITITEMIND) + _
                                       (XLF_SALDOMATERIAL * XLF_CMINDEXADO)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL) / XLF_INDEXADOR
                Else
                    XLF_CUSTOMEDION = XLF_CMNACIONAL
                    XLF_CUSTOMEDIOI = XLF_CMINDEXADO
                End If
        
'GRAVA O SALDO NO ALMOXARIFADO ESPECIFICO
                If XLT_TPDOCUMENTO <> "7" Then
                    XLT_SQL = "UPDATE SaldoMateriais SET "
                    Select Case XLT_NATITEM
                        Case "N"    'COMPRA
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoNormal = " & FunTrataFloat(XLF_VLSLNORMALATUAL)
                        Case "D"    'DOACAO
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoDoacao = " & FunTrataFloat(XLF_VLSLDOACAOATUAL)
                        Case "C"    'CONSIGNACAO
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoConsignacao = " & FunTrataFloat(XLF_VLSLCONSIGATUAL)
                    End Select
                    XLT_SQL = XLT_SQL & " WHERE cere_cd_Pcr='" & XLT_ALMOXARIFADO & "' AND " & _
                              "mate_cd_reduzido=" & XLL_CODMATERIAL
                    Conexao.Execute XLT_SQL
                End If
        
'GRAVA CUSTO MÉDIO
                If XLT_TPMOVIMENTO = "E" Then
                    XLB_CUSTOMEDIO = False
                    XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET "
                    'FOI ACRESCENTADO A GRAVAÇÃO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS DE
                    'TRANSFERÊNCIA PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
                    If (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then  ' Or XLT_TPDOCUMENTO = "6") Then
                        XLT_SQL = XLT_SQL & _
                                  "  slma_vl_CustoMedioNacional = " & FunTrataFloat(XLF_CUSTOMEDION) & _
                                  ", slma_vl_CustoMedioIndexado = " & FunTrataFloat(XLF_CUSTOMEDIOI)
                        XLB_CUSTOMEDIO = True
                    Else
                        If XLF_CMNACIONAL = 0 Then
                            If XLO_MOVIMENTOS!UniMaterial = funUnPadrao(XLO_MOVIMENTOS!CodMaterial) Then
                                XLT_SQL = XLT_SQL & _
                                " slma_vl_CustoMedioNacional = " & _
                                FunTrataFloat(FunNuloVal(XLO_MOVIMENTOS!VlUnItem)) & _
                                ", slma_vl_CustoMedioIndexado = " & _
                                FunTrataFloat(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / XLF_INDEXADOR)
                            Else
                                XLT_SQL = XLT_SQL & _
                                " slma_vl_CustoMedioNacional = " & _
                                FunTrataFloat(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                                FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial)) & _
                                ", slma_vl_CustoMedioIndexado = " & _
                                FunTrataFloat(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                                FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial) / XLF_INDEXADOR)
                            End If
                            XLB_CUSTOMEDIO = True
                        End If
                    End If
                    If XLB_CUSTOMEDIO Then
                        XLT_SQL = XLT_SQL & " WHERE mate_cd_reduzido = " & XLL_CODMATERIAL & " AND empr_cd_empresa=" & CStr(PCodEmpresa)
                        Conexao.Execute XLT_SQL
                    End If
                End If
        
'ATUALIZA VALOR UNITARIO DA SAIDA
                If XLT_TPMOVIMENTO = "S" And XLT_TPDOCUMENTO <> 2 Then
                    If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                        subAtualizaSaida XLL_CODSAIDA, XLF_CMNACIONAL, XLF_CMINDEXADO, XLB_RECALCULACONSUMO
                    End If
                End If
        
'ATUALIZA VALOR UNITARIO DE ENTRADA CASO SEJA APLICAÇÃO DIRETA ou DOAÇÃO ou TRANSFERÊNCIA
                If XLT_TPMOVIMENTO = "E" And (XLT_TPDOCUMENTO = "0" Or XLT_TPDOCUMENTO = "2" Or XLT_TPDOCUMENTO = "5") Then
                    If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                        'Não atualiza o valor unitário para primeiro lançamento de INVENTÁRIO
                        'e nem de Doação
                        If Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "0") And _
                           Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "2") Then
                            SubAtualizaEntrada XLL_CODMOVIMENTO, XLL_CODITEM, XLF_CMNACIONAL
                        End If
                    End If
                End If
                
                XLO_MOVIMENTOS.MoveNext
            Loop
        Else
            'QUANDO EXCLUI O ÚLTIMO CONSUMO
            '*****************************************************
            'ATUALIZANDO OS SALDOS COMPRADO, DOADO E CONSIGNADO ATÉ ESTA DATA (FILTRAR POR CR)
            XLT_SQL = "SELECT sum(case NatItem when 'N' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoComprado, " & _
                        " sum(case NatItem when 'D' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoDoado, " & _
                        " sum(case NatItem when 'C' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoConsignado " & _
                        " FROM ConsESTEntradaSaidas " & _
                        " WHERE empr_cd_empresa=" & PCodEmpresa & " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                        " AND CrEntrada='" & XGT_CODALMOXARIFADO & "'" & _
                        " AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & ""
                                        
            SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
            
            XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!SaldoComprado)
            XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!SaldoDoado)
            XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!SaldoConsignado)
        
            XLO_CMSALDO.Close
            Set XLO_CMSALDO = Nothing
            
            'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMOXARIFADO SELECIONADOS
            XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                      " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                      " slma_vl_CustoMedioIndexado FROM SaldoMateriais " & _
                      " WHERE cere_cd_Pcr='" & XGT_CODALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                      
            SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Dinamico
            XLO_CMSALDO!slma_vl_CustoMedioNacional = XLF_CMNACIONAL
            XLO_CMSALDO!slma_vl_CustoMedioIndexado = XLF_CMINDEXADO
            XLO_CMSALDO!slma_vl_SaldoNormal = XLF_VLSLNORMALATUAL
            XLO_CMSALDO!slma_vl_SaldoDoacao = XLF_VLSLDOACAOATUAL
            XLO_CMSALDO!slma_vl_SaldoConsignacao = XLF_VLSLCONSIGATUAL
            
            XLO_CMSALDO.Update
            
            XLO_CMSALDO.Close
            Set XLO_CMSALDO = Nothing
        End If
        
        XLO_MOVIMENTOS.Close
        Set XLO_MOVIMENTOS = Nothing
    Next
    
'ATUALIZA CUSTO MEDIO DE MATERIAIS QUE NÃO POSUEM MOVIMENTOS
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
        XLT_NATITEM = VLX_ITENS(XGI_INDICE, 14)
        XLT_SQL = "SELECT COUNT(*) AS EXISTE FROM ConsESTEntradaSaidas WHERE empr_cd_empresa=" & _
              CStr(PCodEmpresa) & " AND CodMaterial=" & XLL_CODMATERIAL
        SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico
        If XLO_MOVIMENTOS.Fields("EXISTE") = 0 Then
            XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET slma_vl_SaldoNormal=0, slma_vl_SaldoDoacao=0, " & _
                      "slma_vl_SaldoConsignacao=0, slma_vl_CustoMedioNacional = 0, " & _
                      "slma_vl_CustoMedioIndexado = 0 WHERE empr_cd_empresa=" & _
                      CStr(PCodEmpresa) & " AND mate_cd_reduzido=" & XLL_CODMATERIAL
            Conexao.Execute XLT_SQL
        End If
        XLO_MOVIMENTOS.Close
        Set XLO_MOVIMENTOS = Nothing
    Next
End Sub

Public Sub SubSaldoCMTotal(VLX_ITENS As XArray, XLB_RECALCULACONSUMO As Boolean, XLD_DATANF As Date)

'PARAMETROS
    'VLX_ITENS             VETOR DE ITENS DE MATERIAL A SEREM PROCESSADOS
    'XLD_DATANF            DATA DA NOVA NOTA QUE ESTÁ SENDO INSERIDA
    
'VARIAVEIS
    Dim XLT_SQL                 As String           'ARMAZENA QUEREIS LOCAIS
    Dim XLT_LISTAMATERIAL       As String           'ARMAZENA A LISTA DE MATERIAIS UTLIZADOS
    Dim XLT_ALMOXARIFADO        As String           'CODIGO DO ALMOXARIFADO
    Dim XLL_CODMOVIMENTO        As Long             'CODIGO DO MOVIMENTO
    Dim XLL_CODITEM             As Long             'CODIGO DO ITEM DO MOVIMENTO
    Dim XLL_CODMATERIAL         As Long             'ARMAZENA DO MATERIAL
    Dim XLT_DTMOVIMENTO         As String           'ARMAZENA DATA DO MOVIMENTO
    Dim XLT_TPMOVIMENTO         As String           'ARMAZENA TIPO DO MOVIMENTO: "E" entrada, "S" Saida
    Dim XLT_TPDOCUMENTO         As String           'ARMAZENA O TIPO DE DOCUMENTO: 1- Compra, 2-doação, 3-consginacao, 4-Devolução Centro de Custo, 5-Transferência, 0-Ajuste Inventário
    Dim XLF_VLMERCADORIA        As Double           'ARMAZENA VALOR DA MERCADORIA NA NOTA
    Dim XLB_CHFRETE             As Boolean          'ARMAZENA TIPO DO FRETE = OPCAO DE FRETE NORMAL E FRETE FOB
    Dim XLF_VLFRETE             As Double           'ARMAZENA VALOR DO FRETE NORMAL
    Dim XLF_VLFRETEFOB          As Double           'ARMAZENA VALOR DO FRETE FOB
    Dim XLF_VLSEGURO            As Double           'ARMAZENA VALOR DO SEGURO
    Dim XLF_VLOUTRASDESPESAS    As Double           'ARMAZENA VALOR DE OUTRAS DEPESAS
    Dim XLF_VLDESCONTOS         As Double           'ARMAZENA VALOR DE DESCONTOS
    Dim XLF_VLIPINOTA           As Double           'ARMAZENA VALOR DO TOTAL DO IPI NA NOTA
    Dim XLF_INDEXADOR           As Double           'ARMAZENA VALOR DO IONDEXADOR
    Dim XLF_VLNOTAIPI           As Double           'ARMAZENA VALOR DA NOTA + VALOR DO IPI
    Dim XLF_VLTOTNOTA           As Double           'ARMAZENA VALOR TOTAL DA NOTA
    Dim XLB_PRIMSALDO           As Boolean          'ARMAZENA SE É O PRIMEIRO CALCULO DO SALDO E CM
    Dim XLT_NATITEM             As String           'ARMAZENA A NATUREZA DO ITEM
    Dim XLT_UNFORNECIME         As String           'ARMAZENA A UN DE FORNECIMENTO
    Dim XLF_VLQTITEMMOV         As Double           'ARMAZENA VALOR QUANT. DO ITEM NO MOVIMENTO
    Dim XLF_VLUNITEMMOV         As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO MOVIMENTO EM MOEDA NACIONAL
    Dim XLF_VLIPITEMMOV         As Double           'ARMAZENA O PERC DE IPI DO ITEM NO MOVIMENTO
    Dim XLL_CODSAIDA            As Long             'CODIGO DO MOVIMENTO NO ITEN DE SAIDA
    Dim XLF_VLITEMMOV           As Double           'ARMAZENA VALOR TOTAL DO ITEM NO MOVIMENTO
    Dim XLF_PCITEMMOV           As Double           'ARMAZENA PERCENTUAL DE COMPROMETIMENTO DO ITEM NA NOTA
    Dim XLF_VLUNITITEM          As Double           'ARMAZENA O VALOR UNITARIO TOTAL DO ITEM NA MOEDA NACIONAL
    Dim XLF_VLUNITITEMIND       As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO INDEXADOR
    'Dim XLF_SLNORMAL            As Double           'ARMAZENA SALDO NORMAL
    'Dim XLF_SLDOACAO            As Double           'ARMAZENA SALDO DOACAO
    'Dim XLF_SLCONSIGNACAO       As Double           'ARMAZENA SALDO CONSIGNACAO
    Dim XLF_CMNACIONAL          As Double           'ARMAZENA CUSTO MEDIO NACIONAL
    Dim XLF_CMINDEXADO          As Double           'ARMAZENA CUSTO MEDIO INDEXADO
    Dim XLF_SALDOMATERIAL       As Double           'ARMAZENA SALDO MATERIAL ATUAL
    Dim XLF_VLSLNORMALATUAL     As Double           'ARMAZENA O SALDO ATUAL NORMAL
    Dim XLF_VLSLDOACAOATUAL     As Double           'ARMAZENA O SALDO ATUAL DOACAO
    Dim XLF_VLSLCONSIGATUAL     As Double           'ARMAZENA O SALDO ATUAL CONSIGNACAO
    Dim XLF_CUSTOMEDION         As Double           'ARMAZENA CUSTO MEDIO NACIONAL ATUAL
    Dim XLF_CUSTOMEDIOI         As Double           'ARMAZENA CUSTO MEDIO INDEXADO ATUAL
    Dim XLB_CUSTOMEDIO          As Boolean          'VERIFICA SE ATUALIZA OU NÃO O CUSTO MEDIO
    Dim XLO_CMSALDO             As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM DO ALMOXARIFADO SELECIONADOS
    Dim XLO_SALDO               As ADODB.Recordset  'QUERY PARA PEGAR O SALDO GERAL DO MATERIAL
    Dim XLO_MOVIMENTOS          As ADODB.Recordset  'QUERY COM MOVIMENTO DE MATERIAIS
    Dim XLO_CMANTERIOR          As ADODB.Recordset  'QUERY PARA PEGAR O CUSTO MÉDIO ATÉ UMA DETERMINADA DATA


'FAZER O CM INDEXADO

'SELECIONA OS MATERIAIS ENVOLVIDOS NO CALCULO
    '*XLT_LISTAMATERIAL = "("
    '*XLL_CODMATERIAL = 0
    '*For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
    '*    If XLL_CODMATERIAL <> VLX_ITENS(XGI_INDICE, 9) Then
    '*        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
    '*        If XLT_LISTAMATERIAL <> "(" Then
    '*            XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & ", "
    '*        End If
    '*        XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & XLL_CODMATERIAL
    '*    End If
    '*Next
    '*XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & ")"

    'PEGA VALOR DA MOEDA
    
        XLF_INDEXADOR = FunCotacaoMoedaPadrao(CStr(Format(XLD_DATANF, "mm/dd/yyyy")), True)
        
        'XLF_INDEXADOR = FunCotacaoMoedaPadrao(XLT_DTMOVIMENTO, True)
        
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
    '***CALCULO DO CUSTO MÉDIO ATÉ A DATA ANTERIOR À NOTA QUE ESTÁ SENDO INSERIDA***
    
        '    XLT_SQL = "SELECT SUM(QtItem * (((VlUnItem + VlUnItem * PcIpi / 100)  / (VlMercadoria + VlIpiNota)) * (VlMercadoria - VlDescontos + VlFrete  + VlSeguro + VlOutras + VlIpiNota))) AS VALORANT, " & _
        '                " SUM(QtItem) AS QTDANT FROM ConsESTEntradaSaidas " & _
        '                " WHERE empr_cd_empresa= " & CStr(PCodEmpresa) & " " & _
        '                " AND CodMaterial in " & XLT_LISTAMATERIAL & " " & _
        '                " AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & " AND situacao = 'E' "
        '
        '    SubQOpenRecordset XLO_CMANTERIOR, XLT_SQL, Estatico
        '
        '    If Not XLO_CMANTERIOR.EOF Then
        '        'CUSTO MÉDIO = ((QTD. ANT * CUSTO UNIT ANT) + (QTD COMPRADA * CUSTO UNIT NOVO)) / QTD TOTAL ANT + QTD NOVA
        '        'CONSIDERAMOS COMO QTDCOMPRADA E CUSTO UNIT NOVO, A ÚLTIMA NOTA ANTES DA NOVA, POIS O CUSTO MÉDIO DA NOVA SERÁ
        '        'CALCULADO DEPOIS. O CUSTO MÉDIO ENCONTRADO É AQUELE ANTES DA ENTRADA DA NOVA NOTA
        '        XLF_CMNACIONAL = XLO_CMANTERIOR!VALORANT / XLO_CMANTERIOR!QTDANT
        '    End If
        '    XLO_CMANTERIOR.Close
        '    Set XLO_CMANTERIOR = Nothing
            
            
            
            
         'TODO - INICIO - DOIS ERROS EXISTEM AQUI.
         '1º SE NO MESMO DIA DUAS NOTAS FOREM LANÇADAS COM O MESMO PRODUTO ESSA CONSULTA ABAIXO VAI RETORNAR OS MOVIMENTOS DO DIA ANTERIOR E
         'NÃO VAI CONSIDERAR OS MOVIMENTOS DO DIA EM QUESTÃO
         '2º É QUE SE O CÁCULO DO CUSTO MÉDIO ERRAR EM ALGUM MOMENTO ELE VAI SALVAR NA TABELA ITENSSAIDA E ESSE ERRO SERÁ REPLICADO PARA ADIANTE
            
        XLT_SQL = "SELECT " & _
                    "convert(decimal(18,4), isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0)) AS TotQTDE, " & _
                    "convert(decimal(18,2), isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal * valorunitario WHEN 'S' THEN (- 1 * QtdFinal * valorunitario) END), 0)) AS TotVALOR " & _
                    "FROM ConsESTRelBalancoGeralSM " & _
                    "WHERE " & _
                    "ConsESTRelBalancoGeralSM.Data < " & FunNuloData(XLD_DATANF, NomeSgbd) & " AND " & _
                    "(ConsESTRelBalancoGeralSM.mate_cd_Reduzido=" & CStr(XLL_CODMATERIAL) & ")"
                    
           
        SubQOpenRecordset XLO_CMANTERIOR, XLT_SQL, Estatico
        If Not XLO_CMANTERIOR.EOF Then
            'CUSTO MÉDIO = ((QTD. ANT * CUSTO UNIT ANT) + (QTD COMPRADA * CUSTO UNIT NOVO)) / QTD TOTAL ANT + QTD NOVA
            'CONSIDERAMOS COMO QTDCOMPRADA E CUSTO UNIT NOVO, A ÚLTIMA NOTA ANTES DA NOVA, POIS O CUSTO MÉDIO DA NOVA SERÁ
            'CALCULADO DEPOIS. O CUSTO MÉDIO ENCONTRADO É AQUELE ANTES DA ENTRADA DA NOVA NOTA
            If XLO_CMANTERIOR.Fields("TotQTDE") > 0 Then
                XLF_CMNACIONAL = CDbl(XLO_CMANTERIOR.Fields("TotValor")) / XLO_CMANTERIOR.Fields("TotQTDE")
                If XLF_INDEXADOR <> 0 Then
                    XLF_CMINDEXADO = (CDbl(XLO_CMANTERIOR.Fields("TotValor")) / XLO_CMANTERIOR.Fields("TotQTDE")) / XLF_INDEXADOR
                Else
                    XLF_CMINDEXADO = 0
                End If
            Else
                XLF_CMNACIONAL = 0
            End If
        Else
            XLF_CMNACIONAL = 0
        End If
        XLO_CMANTERIOR.Close
        Set XLO_CMANTERIOR = Nothing
        
        
        'ESSA CONSULTA PODE SER ELIMINADA COM O CALCULO DO CUSTO MEDIO NA PROCEDURE. ELA JA RETORNA O SALDO GERAL EM ESTOQUE
            
        '***ABRE CONSULTA COM SALDO GERAL***
        XLT_SQL = "SELECT sum(case situacao when 'E' then qtItem else qtItem * -1 end) AS SaldoGeral" & _
                    " FROM ConsESTEntradaSaidas " & _
                    " WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND CodMaterial=" & XLL_CODMATERIAL & " " & _
                    " AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & ""
    
        SubQOpenRecordset XLO_SALDO, XLT_SQL, Estatico
        XLF_SALDOMATERIAL = CDbl(FunNuloVal(XLO_SALDO!SaldoGeral))
    
        XLO_SALDO.Close
        Set XLO_SALDO = Nothing
        
        'TODO - INICIO - DOIS ERROS EXISTEM AQUI.
    
    
    
    
        '**************************************************************************************
    
        'ABRE CONSULTA APENAS COM AS ENTRADAS E SAIDAS DO MATERIAL, POSTERIOR À DATA DA NOVA NOTA
        XLT_SQL = "SELECT * FROM ConsESTEntradaSaidas " & _
                    " WHERE empr_cd_empresa= " & CStr(PCodEmpresa) & " " & _
                    " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                    " AND Movimento >= " & FunNuloData(XLD_DATANF, NomeSgbd) & " " & _
                    " ORDER BY CodMaterial, Movimento, CodMovimento" ', Situacao, CodOrdem, CodItem"
        SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico

    'CALCULO SALDO DOS MATERIAIS QUE NÃO FORAM EXCLUIDOS
        If Not XLO_MOVIMENTOS.EOF Then
            XLL_CODMATERIAL = 0
            Do While Not XLO_MOVIMENTOS.EOF
        
        'PEGA INFORMAÇÕES DO MOVIMENTO - NOTA
                XLT_ALMOXARIFADO = FunNulo(XLO_MOVIMENTOS.Fields("CrEntrada"))
                XLL_CODMOVIMENTO = FunNuloVal(XLO_MOVIMENTOS.Fields("CodOrdem"))
                XLL_CODITEM = FunNulo(XLO_MOVIMENTOS.Fields("CodItem"))
                XLT_DTMOVIMENTO = FunNuloData(XLO_MOVIMENTOS.Fields("Movimento"), NomeSgbd)
                XLT_TPMOVIMENTO = FunNulo(XLO_MOVIMENTOS.Fields("Situacao"))
                XLT_TPDOCUMENTO = FunNulo(XLO_MOVIMENTOS.Fields("TipoDocumento"))
                XLF_VLMERCADORIA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlMercadoria"))
                If FunNulo(XLO_MOVIMENTOS.Fields("ChFrete")) = "S" Then
                    XLB_CHFRETE = True
                    XLF_VLFRETE = 0
                    XLF_VLFRETEFOB = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFreteFob"))
                Else
                    XLB_CHFRETE = False
                    XLF_VLFRETE = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFrete"))
                    XLF_VLFRETEFOB = 0
                End If
                XLF_VLSEGURO = FunNuloVal(XLO_MOVIMENTOS.Fields("VlSeguro"))
                XLF_VLOUTRASDESPESAS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlOutras"))
                XLF_VLDESCONTOS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlDescontos"))
                XLF_VLIPINOTA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlIpiNota"))
                
        'PEGA VALOR DA MOEDA
                XLF_INDEXADOR = FunCotacaoMoedaPadrao(XLT_DTMOVIMENTO, True)
                
        'CALCULA VL MERCADORIA + VL IPI NOTA
                XLF_VLNOTAIPI = XLF_VLMERCADORIA + XLF_VLIPINOTA
                        
        'CALCULO VL TOTAL DA NOTA: (VL MERC + VL FRETE + VL SEGURO + VL OUTR. + VL IPI ) - VL DESC
                If Not XLB_CHFRETE Then 'FRETE NORMAL
                    XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETE + _
                                     XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                                     XLF_VLIPINOTA) - XLF_VLDESCONTOS
                    
                Else                    'FRETE FOB
                    XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETEFOB + _
                                     XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                                     XLF_VLIPINOTA) - XLF_VLDESCONTOS
                End If
        
        'PEGA INFORMAÇÕES SOBRE O ITEM
                If XLL_CODMATERIAL <> XLO_MOVIMENTOS.Fields("CodMaterial") Then
                    XLB_PRIMSALDO = True
                    XLL_CODMATERIAL = XLO_MOVIMENTOS.Fields("CodMaterial")
                Else
                    XLB_PRIMSALDO = False
                End If
        
        'NATUREZA
                XLT_NATITEM = FunNulo(XLO_MOVIMENTOS.Fields("NatItem"))
        
        'UN FORNECIMENTO
                XLT_UNFORNECIME = FunNulo(XLO_MOVIMENTOS.Fields("UniMaterial"))
        
        'QUANTIDADE NA UNID DE CONTROLE
                XLF_VLQTITEMMOV = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                                                           XLT_UNFORNECIME, _
                                                           FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")))
        
        'VALOR UNITARIO
                XLF_VLUNITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("VlUnItem")) * (FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")) / XLF_VLQTITEMMOV)
        
        'IPI
                XLF_VLIPITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("PcIpi"))
                If XLT_TPMOVIMENTO = "S" Then
                    XLL_CODSAIDA = FunNuloVal(XLO_MOVIMENTOS.Fields("CodItem"))
                End If
        
        'CALCULO DE VL UNITARIO
                If XLT_TPMOVIMENTO = "E" Then
                    XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) _
                        * (XLF_VLIPITEMMOV / 100))
                    If XLF_VLNOTAIPI <> 0 Then 'Na exclusão de uma nota da APAE, a variável XLF_VLNOTAIPI veio com 0. Avaliar a causa!
                        XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
                    End If
                    XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
                    If XLF_INDEXADOR > 0 Then
                        XLF_VLUNITITEMIND = XLF_VLUNITITEM / XLF_INDEXADOR
                    Else
                        XLF_VLUNITITEMIND = XLF_VLUNITITEM
                    End If
                End If
        
        'PEGA INFORMAÇÕES SOBRE SALDO E CM
                If XLB_PRIMSALDO Then
                    '*****************************************************
                    'ATUALIZANDO OS SALDOS COMPRADO, DOADO E CONSIGNADO ATÉ ESTA DATA (FILTRAR POR CR)
                    XLT_SQL = "SELECT sum(case NatItem when 'N' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoComprado, " & _
                                " sum(case NatItem when 'D' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoDoado, " & _
                                " sum(case NatItem when 'C' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoConsignado " & _
                                " FROM ConsESTEntradaSaidas " & _
                                " WHERE empr_cd_empresa=" & PCodEmpresa & " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                                " AND CrEntrada='" & XLT_ALMOXARIFADO & "' AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & ""
                             
                    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
                    
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!SaldoComprado)
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!SaldoDoado)
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!SaldoConsignado)
                
                    XLO_CMSALDO.Close
                    Set XLO_CMSALDO = Nothing
                    
                    'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMOXARIFADO SELECIONADOS
                    XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                              " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                              " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                              XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                              
                    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Dinamico
                    XLO_CMSALDO!slma_vl_CustoMedioNacional = XLF_CMNACIONAL
                    XLO_CMSALDO!slma_vl_CustoMedioIndexado = XLF_CMINDEXADO
                    XLO_CMSALDO!slma_vl_SaldoNormal = XLF_VLSLNORMALATUAL
                    XLO_CMSALDO!slma_vl_SaldoDoacao = XLF_VLSLDOACAOATUAL
                    XLO_CMSALDO!slma_vl_SaldoConsignacao = XLF_VLSLCONSIGATUAL
                    
                    XLO_CMSALDO.Update
                    
                    XLO_CMSALDO.Close
                    Set XLO_CMSALDO = Nothing
        
                    '*****************************************************
                End If
              
                'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMORARIFADO SELECIONADOS
                XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                          " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                          " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                          XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                          
                SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
                XLF_CMNACIONAL = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioNacional)
                XLF_CMINDEXADO = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioIndexado)
                
                If XLT_TPDOCUMENTO <> "7" Then
                    If XLT_TPMOVIMENTO = "E" Then
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) + XLF_VLQTITEMMOV
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) + XLF_VLQTITEMMOV
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) + XLF_VLQTITEMMOV
                    Else
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) - XLF_VLQTITEMMOV
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) - XLF_VLQTITEMMOV
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) - XLF_VLQTITEMMOV
                    End If
                Else
                    If XLT_TPMOVIMENTO = "E" Then
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                    Else
                        XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                        XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                        XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                    End If
                End If
                XLO_CMSALDO.Close
                Set XLO_CMSALDO = Nothing
        
                'CASO SEJA UMA ENTRADA, CALCULA O CUSTO MEDIO
                'FOI ACRESCENTADO O CALCULO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS
                'DE TRANSFERÊNCIA (6) PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
                If XLT_TPMOVIMENTO = "E" And _
                (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then 'Or XLT_TPDOCUMENTO = "5" Or XLT_TPDOCUMENTO = "4") Then
                    XLF_CUSTOMEDION = ((XLF_VLQTITEMMOV * XLF_VLUNITITEM) + _
                                       (XLF_SALDOMATERIAL * XLF_CMNACIONAL)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
                    XLF_CUSTOMEDIOI = ((XLF_VLQTITEMMOV * XLF_VLUNITITEMIND) + _
                                       (XLF_SALDOMATERIAL * XLF_CMINDEXADO)) / _
                                       (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
                Else
                    XLF_CUSTOMEDION = XLF_CMNACIONAL
                    XLF_CUSTOMEDIOI = XLF_CMINDEXADO
                End If
        
                'GRAVA O SALDO NO ALMOXARIFADO ESPECIFICO
                If XLT_TPDOCUMENTO <> "7" Then
                    XLT_SQL = "UPDATE SaldoMateriais SET "
                    Select Case XLT_NATITEM
                        Case "N"    'COMPRA
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoNormal = " & FunTrataFloat(XLF_VLSLNORMALATUAL)
                        Case "D"    'DOACAO
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoDoacao = " & FunTrataFloat(XLF_VLSLDOACAOATUAL)
                        Case "C"    'CONSIGNACAO
                            XLT_SQL = XLT_SQL & "slma_vl_SaldoConsignacao = " & FunTrataFloat(XLF_VLSLCONSIGATUAL)
                    End Select
                    XLT_SQL = XLT_SQL & " WHERE cere_cd_Pcr='" & XLT_ALMOXARIFADO & "' AND " & _
                              "mate_cd_reduzido=" & XLL_CODMATERIAL
                    Conexao.Execute XLT_SQL
                End If
        
                'GRAVA CUSTO MÉDIO
                If XLT_TPMOVIMENTO = "E" Then
                    XLB_CUSTOMEDIO = False
                    XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET "
                    'FOI ACRESCENTADO A GRAVAÇÃO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS DE
                    'TRANSFERÊNCIA PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
                    If (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then  ' Or XLT_TPDOCUMENTO = "6") Then
                        XLT_SQL = XLT_SQL & _
                                  "  slma_vl_CustoMedioNacional = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDION, 4)) & _
                                  ", slma_vl_CustoMedioIndexado = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDIOI, 4))
                        XLB_CUSTOMEDIO = True
                    Else
                        If XLF_CMNACIONAL = 0 Then
                            If XLO_MOVIMENTOS!UniMaterial = funUnPadrao(XLO_MOVIMENTOS!CodMaterial) Then
                                XLT_SQL = XLT_SQL & _
                                " slma_vl_CustoMedioNacional = " & _
                                FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem), 4)) & _
                                ", slma_vl_CustoMedioIndexado = " & _
                                FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem), 4) / XLF_INDEXADOR)
                            Else
                                XLT_SQL = XLT_SQL & _
                                " slma_vl_CustoMedioNacional = " & _
                                FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                                FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial), 4)) & _
                                ", slma_vl_CustoMedioIndexado = " & _
                                FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                                FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial), 4) / XLF_INDEXADOR)
                            End If
                            XLB_CUSTOMEDIO = True
                        End If
                    End If
                    If XLB_CUSTOMEDIO Then
                        XLT_SQL = XLT_SQL & " WHERE mate_cd_reduzido=" & XLL_CODMATERIAL & " AND empr_cd_empresa=" & CStr(PCodEmpresa)
                        Conexao.Execute XLT_SQL
                    End If
                End If
        
        'ATUALIZA VALOR UNITARIO DA SAIDA
                If XLT_TPMOVIMENTO = "S" And XLT_TPDOCUMENTO <> 2 Then
                    If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                        subAtualizaSaida XLL_CODSAIDA, XLF_CMNACIONAL, XLF_CMINDEXADO, XLB_RECALCULACONSUMO
                    End If
                End If
        
        'ATUALIZA VALOR UNITARIO DE ENTRADA CASO SEJA APLICAÇÃO DIRETA ou DOAÇÃO ou TRANSFERÊNCIA
                If XLT_TPMOVIMENTO = "E" And (XLT_TPDOCUMENTO = "0" Or XLT_TPDOCUMENTO = "2" Or XLT_TPDOCUMENTO = "5") Then
                    If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                        'Não atualiza o valor unitário para primeiro lançamento de INVENTÁRIO
                        'e nem de Doação
                        If Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "0") And _
                           Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "2") Then
                            SubAtualizaEntrada XLL_CODMOVIMENTO, XLL_CODITEM, XLF_CMNACIONAL
                        End If
                    End If
                End If
                
                XLO_MOVIMENTOS.MoveNext
            Loop
        Else
            'QUANDO EXCLUI O ÚLTIMO CONSUMO
            '*****************************************************
            'ATUALIZANDO OS SALDOS COMPRADO, DOADO E CONSIGNADO ATÉ ESTA DATA (FILTRAR POR CR)
            XLT_SQL = "SELECT sum(case NatItem when 'N' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoComprado, " & _
                        " sum(case NatItem when 'D' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoDoado, " & _
                        " sum(case NatItem when 'C' then (case situacao when 'E' then qtItem else qtItem * -1 end) end) as SaldoConsignado " & _
                        " FROM ConsESTEntradaSaidas " & _
                        " WHERE empr_cd_empresa=" & PCodEmpresa & " AND CodMaterial = " & XLL_CODMATERIAL & " " & _
                        " AND CrEntrada='" & XGT_CODALMOXARIFADO & "'" & _
                        " AND Movimento < " & FunNuloData(XLD_DATANF, NomeSgbd) & ""
                                        
            SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
            
            XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!SaldoComprado)
            XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!SaldoDoado)
            XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!SaldoConsignado)
        
            XLO_CMSALDO.Close
            Set XLO_CMSALDO = Nothing
            
            'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMOXARIFADO SELECIONADOS
            XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                      " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                      " slma_vl_CustoMedioIndexado FROM SaldoMateriais " & _
                      " WHERE cere_cd_Pcr='" & XGT_CODALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                      
            SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Dinamico
            XLO_CMSALDO!slma_vl_CustoMedioNacional = XLF_CMNACIONAL
            XLO_CMSALDO!slma_vl_CustoMedioIndexado = XLF_CMINDEXADO
            XLO_CMSALDO!slma_vl_SaldoNormal = XLF_VLSLNORMALATUAL
            XLO_CMSALDO!slma_vl_SaldoDoacao = XLF_VLSLDOACAOATUAL
            XLO_CMSALDO!slma_vl_SaldoConsignacao = XLF_VLSLCONSIGATUAL
            
            XLO_CMSALDO.Update
            
            XLO_CMSALDO.Close
            Set XLO_CMSALDO = Nothing
        End If
        
        XLO_MOVIMENTOS.Close
        Set XLO_MOVIMENTOS = Nothing
    Next
    
'ATUALIZA CUSTO MEDIO DE MATERIAIS QUE NÃO POSUEM MOVIMENTOS
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
        XLT_NATITEM = VLX_ITENS(XGI_INDICE, 14)
        XLT_SQL = "SELECT COUNT(*) AS EXISTE FROM ConsESTEntradaSaidas WHERE empr_cd_empresa=" & _
              CStr(PCodEmpresa) & " AND CodMaterial=" & XLL_CODMATERIAL
        SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico
        If XLO_MOVIMENTOS.Fields("EXISTE") = 0 Then
            XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET slma_vl_SaldoNormal=0, slma_vl_SaldoDoacao=0, " & _
                      "slma_vl_SaldoConsignacao=0, slma_vl_CustoMedioNacional = 0, " & _
                      "slma_vl_CustoMedioIndexado = 0 WHERE empr_cd_empresa=" & _
                      CStr(PCodEmpresa) & " AND mate_cd_reduzido=" & XLL_CODMATERIAL
            Conexao.Execute XLT_SQL
        End If
        XLO_MOVIMENTOS.Close
        Set XLO_MOVIMENTOS = Nothing
    Next
End Sub



'efetual calculo de saldo e custo medio no banco
Public Sub SubSaldoCMTotal_AntesDoNovoCalculoDeCustoMedio(VLX_ITENS As XArray, XLB_RECALCULACONSUMO As Boolean)

'PARAMETROS
    'VLX_ITENS             VETOR DE ITENS DE MATERIAL A SEREM PROCESSADOS

'VARIAVEIS
    Dim XLT_SQL                 As String           'ARMAZENA QUEREIS LOCAIS
    Dim XLT_LISTAMATERIAL       As String           'ARMAZENA A LISTA DE MATERIAIS UTLIZADOS
    Dim XLT_ALMOXARIFADO        As String           'CODIGO DO ALMOXARIFADO
    Dim XLL_CODMOVIMENTO        As Long             'CODIGO DO MOVIMENTO
    Dim XLL_CODITEM             As Long             'CODIGO DO ITEM DO MOVIMENTO
    Dim XLL_CODMATERIAL         As Long             'ARMAZENA DO MATERIAL
    Dim XLT_DTMOVIMENTO         As String           'ARMAZENA DATA DO MOVIMENTO
    Dim XLT_TPMOVIMENTO         As String           'ARMAZENA TIPO DO MOVIMENTO: "E" entrada, "S" Saida
    Dim XLT_TPDOCUMENTO         As String           'ARMAZENA O TIPO DE DOCUMENTO: 1- Compra, 2-doação, 3-consginacao, 4-Devolução Centro de Custo, 5-Transferência, 0-Ajuste Inventário
    Dim XLF_VLMERCADORIA        As Double           'ARMAZENA VALOR DA MERCADORIA NA NOTA
    Dim XLB_CHFRETE             As Boolean          'ARMAZENA TIPO DO FRETE = OPCAO DE FRETE NORMAL E FRETE FOB
    Dim XLF_VLFRETE             As Double           'ARMAZENA VALOR DO FRETE NORMAL
    Dim XLF_VLFRETEFOB          As Double           'ARMAZENA VALOR DO FRETE FOB
    Dim XLF_VLSEGURO            As Double           'ARMAZENA VALOR DO SEGURO
    Dim XLF_VLOUTRASDESPESAS    As Double           'ARMAZENA VALOR DE OUTRAS DEPESAS
    Dim XLF_VLDESCONTOS         As Double           'ARMAZENA VALOR DE DESCONTOS
    Dim XLF_VLIPINOTA           As Double           'ARMAZENA VALOR DO TOTAL DO IPI NA NOTA
    Dim XLF_INDEXADOR           As Double           'ARMAZENA VALOR DO IONDEXADOR
    Dim XLF_VLNOTAIPI           As Double           'ARMAZENA VALOR DA NOTA + VALOR DO IPI
    Dim XLF_VLTOTNOTA           As Double           'ARMAZENA VALOR TOTAL DA NOTA
    Dim XLB_PRIMSALDO           As Boolean          'ARMAZENA SE É O PRIMEIRO CALCULO DO SALDO E CM
    Dim XLT_NATITEM             As String           'ARMAZENA A NATUREZA DO ITEM
    Dim XLT_UNFORNECIME         As String           'ARMAZENA A UN DE FORNECIMENTO
    Dim XLF_VLQTITEMMOV         As Double           'ARMAZENA VALOR QUANT. DO ITEM NO MOVIMENTO
    Dim XLF_VLUNITEMMOV         As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO MOVIMENTO EM MOEDA NACIONAL
    Dim XLF_VLIPITEMMOV         As Double           'ARMAZENA O PERC DE IPI DO ITEM NO MOVIMENTO
    Dim XLL_CODSAIDA            As Long             'CODIGO DO MOVIMENTO NO ITEN DE SAIDA
    Dim XLF_VLITEMMOV           As Double           'ARMAZENA VALOR TOTAL DO ITEM NO MOVIMENTO
    Dim XLF_PCITEMMOV           As Double           'ARMAZENA PERCENTUAL DE COMPROMETIMENTO DO ITEM NA NOTA
    Dim XLF_VLUNITITEM          As Double           'ARMAZENA O VALOR UNITARIO TOTAL DO ITEM NA MOEDA NACIONAL
    Dim XLF_VLUNITITEMIND       As Double           'ARMAZENA VALOR UNITARIO DO ITEM NO INDEXADOR
    'Dim XLF_SLNORMAL            As Double           'ARMAZENA SALDO NORMAL
    'Dim XLF_SLDOACAO            As Double           'ARMAZENA SALDO DOACAO
    'Dim XLF_SLCONSIGNACAO       As Double           'ARMAZENA SALDO CONSIGNACAO
    Dim XLF_CMNACIONAL          As Double           'ARMAZENA CUSTO MEDIO NACIONAL
    Dim XLF_CMINDEXADO          As Double           'ARMAZENA CUSTO MEDIO INDEXADO
    Dim XLF_SALDOMATERIAL       As Double           'ARMAZENA SALDO MATERIAL ATUAL
    Dim XLF_VLSLNORMALATUAL     As Double           'ARMAZENA O SALDO ATUAL NORMAL
    Dim XLF_VLSLDOACAOATUAL     As Double           'ARMAZENA O SALDO ATUAL DOACAO
    Dim XLF_VLSLCONSIGATUAL     As Double           'ARMAZENA O SALDO ATUAL CONSIGNACAO
    Dim XLF_CUSTOMEDION         As Double           'ARMAZENA CUSTO MEDIO NACIONAL ATUAL
    Dim XLF_CUSTOMEDIOI         As Double           'ARMAZENA CUSTO MEDIO INDEXADO ATUAL
    Dim XLB_CUSTOMEDIO          As Boolean          'VERIFICA SE ATUALIZA OU NÃO O CUSTO MEDIO
    Dim XLO_CMSALDO             As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM DO ALMOXARIFADO SELECIONADOS
    Dim XLO_SALDO               As ADODB.Recordset  'QUERY PARA PEGAR O SALDO GERAL DO MATERIAL
    Dim XLO_MOVIMENTOS          As ADODB.Recordset  'QUERY COM MOVIMENTO DE MATERIAIS

'SELECIONA OS MATERIAIS ENVOLVIDOS NO CALCULO
    XLT_LISTAMATERIAL = "("
    XLL_CODMATERIAL = 0
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        If XLL_CODMATERIAL <> VLX_ITENS(XGI_INDICE, 9) Then
            XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
            If XLT_LISTAMATERIAL <> "(" Then
                XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & ", "
            End If
            XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & XLL_CODMATERIAL
        End If
    Next
    XLT_LISTAMATERIAL = XLT_LISTAMATERIAL & ")"

'ABRE CONSULTA COM AS ENTRADAS E SAIDAS DO MATERIAL
    XLT_SQL = "SELECT * FROM ConsESTEntradaSaidas WHERE empr_cd_empresa=" & _
              CStr(PCodEmpresa) & " AND CodMaterial in " & _
              XLT_LISTAMATERIAL & " ORDER BY CodMaterial, Movimento, CodMovimento" ', Situacao, CodOrdem, CodItem"
    SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico

'CALCULO SALDO DOS MATERIAIS QUE NÃO FORAM EXCLUIDOS
    XLL_CODMATERIAL = 0
    Do While Not XLO_MOVIMENTOS.EOF

        If XLO_MOVIMENTOS.Bookmark = 189 Then
            XLT_SQL = XLT_SQL
        End If
'PEGA INFORMAÇÕES DO MOVIMENTO - NOTA
        XLT_ALMOXARIFADO = FunNulo(XLO_MOVIMENTOS.Fields("CrEntrada"))
        XLL_CODMOVIMENTO = FunNuloVal(XLO_MOVIMENTOS.Fields("CodOrdem"))
        XLL_CODITEM = FunNulo(XLO_MOVIMENTOS.Fields("CodItem"))
        XLT_DTMOVIMENTO = FunNuloData(XLO_MOVIMENTOS.Fields("Movimento"), NomeSgbd)
        XLT_TPMOVIMENTO = FunNulo(XLO_MOVIMENTOS.Fields("Situacao"))
        XLT_TPDOCUMENTO = FunNulo(XLO_MOVIMENTOS.Fields("TipoDocumento"))
        XLF_VLMERCADORIA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlMercadoria"))
        If FunNulo(XLO_MOVIMENTOS.Fields("ChFrete")) = "S" Then
            XLB_CHFRETE = True
            XLF_VLFRETE = 0
            XLF_VLFRETEFOB = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFreteFob"))
        Else
            XLB_CHFRETE = False
            XLF_VLFRETE = FunNuloVal(XLO_MOVIMENTOS.Fields("VlFrete"))
            XLF_VLFRETEFOB = 0
        End If
        XLF_VLSEGURO = FunNuloVal(XLO_MOVIMENTOS.Fields("VlSeguro"))
        XLF_VLOUTRASDESPESAS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlOutras"))
        XLF_VLDESCONTOS = FunNuloVal(XLO_MOVIMENTOS.Fields("VlDescontos"))
        XLF_VLIPINOTA = FunNuloVal(XLO_MOVIMENTOS.Fields("VlIpiNota"))
                
'PEGA VALOR DA MOEDA
        XLF_INDEXADOR = FunCotacaoMoedaPadrao(XLT_DTMOVIMENTO, True)
        
'CALCULA VL MERCADORIA + VL IPI NOTA
        XLF_VLNOTAIPI = XLF_VLMERCADORIA + XLF_VLIPINOTA
                
'CALCULO VL TOTAL DA NOTA: (VL MERC + VL FRETE + VL SEGURO + VL OUTR. + VL IPI ) - VL DESC
        If Not XLB_CHFRETE Then 'FRETE NORMAL
            XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETE + _
                             XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                             XLF_VLIPINOTA) - XLF_VLDESCONTOS
            
        Else                    'FRETE FOB
            XLF_VLTOTNOTA = (XLF_VLMERCADORIA + XLF_VLFRETEFOB + _
                             XLF_VLSEGURO + XLF_VLOUTRASDESPESAS + _
                             XLF_VLIPINOTA) - XLF_VLDESCONTOS
        End If

'PEGA INFORMAÇÕES SOBRE O ITEM
        If XLL_CODMATERIAL <> XLO_MOVIMENTOS.Fields("CodMaterial") Then
            XLB_PRIMSALDO = True
            XLL_CODMATERIAL = XLO_MOVIMENTOS.Fields("CodMaterial")
        Else
            XLB_PRIMSALDO = False
        End If

'NATUREZA
        XLT_NATITEM = FunNulo(XLO_MOVIMENTOS.Fields("NatItem"))

'UN FORNECIMENTO
        XLT_UNFORNECIME = FunNulo(XLO_MOVIMENTOS.Fields("UniMaterial"))

'QUANTIDADE NA UNID DE CONTROLE
        XLF_VLQTITEMMOV = FunConverteUnContrPadrao(XLL_CODMATERIAL, _
                                                   XLT_UNFORNECIME, _
                                                   FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")))

'VALOR UNITARIO
        XLF_VLUNITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("VlUnItem")) * (FunNuloVal(XLO_MOVIMENTOS.Fields("QtItem")) / XLF_VLQTITEMMOV)

'IPI
        XLF_VLIPITEMMOV = FunNuloVal(XLO_MOVIMENTOS.Fields("PcIpi"))
        If XLT_TPMOVIMENTO = "S" Then
            XLL_CODSAIDA = FunNuloVal(XLO_MOVIMENTOS.Fields("CodItem"))
        End If

'CALCULO DE VL UNITARIO
        If XLT_TPMOVIMENTO = "E" Then
            XLF_VLITEMMOV = (XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) + ((XLF_VLQTITEMMOV * XLF_VLUNITEMMOV) _
                * (XLF_VLIPITEMMOV / 100))
            If XLF_VLNOTAIPI <> 0 Then 'Na exclusão de uma nota da APAE, a variável XLF_VLNOTAIPI veio com 0. Avaliar a causa!
                XLF_PCITEMMOV = XLF_VLITEMMOV / XLF_VLNOTAIPI
            End If
            XLF_VLUNITITEM = (XLF_VLTOTNOTA * XLF_PCITEMMOV) / XLF_VLQTITEMMOV
            If XLF_INDEXADOR > 0 Then
                XLF_VLUNITITEMIND = XLF_VLUNITITEM / XLF_INDEXADOR
            Else
                XLF_VLUNITITEMIND = XLF_VLUNITITEM
            End If
        End If

'PEGA INFORMAÇÕES SOBRE SALDO E CM
        If XLB_PRIMSALDO Then
            'XLF_SLNORMAL = 0
            'XLF_SLDOACAO = 0
            'XLF_SLCONSIGNACAO = 0
            XLF_CMNACIONAL = 0
            XLF_CMINDEXADO = 0
            XLF_SALDOMATERIAL = 0
            Select Case XLT_NATITEM
                Case "N"
                    XLF_VLSLNORMALATUAL = XLF_VLQTITEMMOV
                    XLF_VLSLDOACAOATUAL = 0
                    XLF_VLSLCONSIGATUAL = 0
                Case "D"
                    XLF_VLSLNORMALATUAL = 0
                    XLF_VLSLDOACAOATUAL = XLF_VLQTITEMMOV
                    XLF_VLSLCONSIGATUAL = 0
                Case "C"
                    XLF_VLSLNORMALATUAL = 0
                    XLF_VLSLDOACAOATUAL = 0
                    XLF_VLSLCONSIGATUAL = XLF_VLQTITEMMOV
            End Select
            XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET " & _
                      "slma_vl_SaldoNormal = 0, " & _
                      "slma_vl_SaldoDoacao = 0, " & _
                      "slma_vl_SaldoConsignacao = 0, " & _
                      "slma_vl_CustoMedioNacional = 0, " & _
                      "slma_vl_CustoMedioIndexado = 0 WHERE " & _
                      "mate_cd_reduzido=" & XLL_CODMATERIAL & _
                      " AND empr_cd_empresa=" & CStr(PCodEmpresa)
            Conexao.Execute XLT_SQL
        Else
        'ABRE CONSULTA COM SALDO GERAL
            'XLT_SQL = "SELECT mate_cd_Reduzido, empr_cd_Empresa, SUM(slma_vl_SaldoNormal) AS SaldCompra, " & _
                      "       SUM(slma_vl_SaldoDoacao) as SaldDoado, " & _
                      "       SUM(slma_vl_SaldoConsignacao) AS SaldConsignacao " & _
                      "FROM SaldoMateriais LEFT OUTER JOIN CentroResultados " & _
                      "       ON SaldoMateriais.cere_cd_Pcr = CentroResultados.cere_cd_Pcr " & _
                      "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND mate_cd_reduzido=" & XLL_CODMATERIAL & _
                      "GROUP BY mate_cd_Reduzido, empr_cd_Empresa "
            
            XLT_SQL = "SELECT SUM(slma_vl_SaldoNormal) AS SaldCompra, " & _
                      "       SUM(slma_vl_SaldoDoacao) as SaldDoado " & _
                      "FROM SaldoMateriais LEFT OUTER JOIN CentroResultados " & _
                      "       ON SaldoMateriais.cere_cd_Pcr = CentroResultados.cere_cd_Pcr " & _
                      "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND mate_cd_reduzido=" & XLL_CODMATERIAL
                      
            SubQOpenRecordset XLO_SALDO, XLT_SQL, Estatico
            XLF_SALDOMATERIAL = CDbl(FunNuloVal(XLO_SALDO!SaldCompra)) + CDbl(FunNuloVal(XLO_SALDO!SaldDoado))
            
            XLO_SALDO.Close
            Set XLO_SALDO = Nothing
            

        'ABRE CONSULTA COM SALDO E CUSTO MEDIO DO ALMORARIFADO SELECIONADOS
            'XLT_SQL = "SELECT mate_cd_Reduzido,slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                      " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                      " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                      XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
            
            XLT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, " & _
                      " slma_vl_SaldoConsignacao, slma_vl_CustoMedioNacional, " & _
                      " slma_vl_CustoMedioIndexado FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
                      XLT_ALMOXARIFADO & "' AND mate_cd_reduzido=" & XLL_CODMATERIAL
                      
            SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
            'XLF_SLNORMAL = FunNuloVal(XLO_CMSALDO!SaldoNormal)
            'XLF_SLDOACAO = FunNuloVal(XLO_CMSALDO!SaldoDoacao)
            'XLF_SLCONSIGNACAO = FunNuloVal(XLO_CMSALDO!SaldoConsignacao)
            XLF_CMNACIONAL = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioNacional)
            XLF_CMINDEXADO = FunNuloVal(XLO_CMSALDO!slma_vl_CustoMedioIndexado)
            
            
            If XLT_TPDOCUMENTO <> "7" Then
                If XLT_TPMOVIMENTO = "E" Then
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) + XLF_VLQTITEMMOV
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) + XLF_VLQTITEMMOV
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) + XLF_VLQTITEMMOV
                Else
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal) - XLF_VLQTITEMMOV
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao) - XLF_VLQTITEMMOV
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao) - XLF_VLQTITEMMOV
                End If
            Else
                If XLT_TPMOVIMENTO = "E" Then
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                Else
                    XLF_VLSLNORMALATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)
                    XLF_VLSLDOACAOATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)
                    XLF_VLSLCONSIGATUAL = FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)
                End If
            End If
            XLO_CMSALDO.Close
            Set XLO_CMSALDO = Nothing
        End If

'CASO SEJA UMA ENTRADA, CALCULA O CUSTO MEDIO
        'FOI ACRESCENTADO O CALCULO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS
        'DE TRANSFERÊNCIA (6) PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
        If XLT_TPMOVIMENTO = "E" And (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then 'Or XLT_TPDOCUMENTO = "5" Or XLT_TPDOCUMENTO = "4") Then
            XLF_CUSTOMEDION = ((XLF_VLQTITEMMOV * XLF_VLUNITITEM) + _
                               (XLF_SALDOMATERIAL * XLF_CMNACIONAL)) / _
                               (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
            XLF_CUSTOMEDIOI = ((XLF_VLQTITEMMOV * XLF_VLUNITITEMIND) + _
                               (XLF_SALDOMATERIAL * XLF_CMINDEXADO)) / _
                               (XLF_VLQTITEMMOV + XLF_SALDOMATERIAL)
        Else
            XLF_CUSTOMEDION = XLF_CMNACIONAL
            XLF_CUSTOMEDIOI = XLF_CMINDEXADO
        End If

'GRAVA O SALDO NO ALMOXARIFADO ESPECIFICO
        If XLT_TPDOCUMENTO <> "7" Then
            XLT_SQL = "UPDATE SaldoMateriais SET "
            Select Case XLT_NATITEM
                Case "N"    'COMPRA
                    XLT_SQL = XLT_SQL & "slma_vl_SaldoNormal = " & FunTrataFloat(XLF_VLSLNORMALATUAL)
                Case "D"    'DOACAO
                    XLT_SQL = XLT_SQL & "slma_vl_SaldoDoacao = " & FunTrataFloat(XLF_VLSLDOACAOATUAL)
                Case "C"    'CONSIGNACAO
                    XLT_SQL = XLT_SQL & "slma_vl_SaldoConsignacao = " & FunTrataFloat(XLF_VLSLCONSIGATUAL)
            End Select
            XLT_SQL = XLT_SQL & " WHERE cere_cd_Pcr='" & XLT_ALMOXARIFADO & "' AND " & _
                      "mate_cd_reduzido=" & XLL_CODMATERIAL
            Conexao.Execute XLT_SQL
        End If

'GRAVA CUSTO MÉDIO
        If XLT_TPMOVIMENTO = "E" Then
            XLB_CUSTOMEDIO = False
            XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET "
        'FOI ACRESCENTADO A GRAVAÇÃO DO CUSTO MÉDIO PARA ENTRADAS ISOLADAS DE
        'TRANSFERÊNCIA PARA CONSIDERAR TRANSFERÊNCIA DE MATERIAIS ENTRE OBRAS
            If (XLT_TPDOCUMENTO = "1" Or XLT_TPDOCUMENTO = "7" Or XLT_TPDOCUMENTO = "6") Then  ' Or XLT_TPDOCUMENTO = "6") Then
                XLT_SQL = XLT_SQL & _
                          "  slma_vl_CustoMedioNacional = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDION, 4)) & _
                          ", slma_vl_CustoMedioIndexado = " & FunTrataFloat(FormatNumber(XLF_CUSTOMEDIOI, 4))
                XLB_CUSTOMEDIO = True
            Else
                If XLF_CMNACIONAL = 0 Then
                    If XLO_MOVIMENTOS!UniMaterial = funUnPadrao(XLO_MOVIMENTOS!CodMaterial) Then
                        XLT_SQL = XLT_SQL & _
                        " slma_vl_CustoMedioNacional = " & _
                        FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem), 4)) & _
                        ", slma_vl_CustoMedioIndexado = " & _
                        FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem), 4) / XLF_INDEXADOR)
                    Else
                        XLT_SQL = XLT_SQL & _
                        " slma_vl_CustoMedioNacional = " & _
                        FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                        FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial), 4)) & _
                        ", slma_vl_CustoMedioIndexado = " & _
                        FunTrataFloat(FormatNumber(FunNuloVal(XLO_MOVIMENTOS!VlUnItem) / _
                        FunFatorUnPadrao(XLO_MOVIMENTOS!CodMaterial, XLO_MOVIMENTOS!UniMaterial), 4) / XLF_INDEXADOR)
                    End If
                    XLB_CUSTOMEDIO = True
                End If
            End If
            If XLB_CUSTOMEDIO Then
                XLT_SQL = XLT_SQL & " WHERE mate_cd_reduzido=" & XLL_CODMATERIAL & " AND empr_cd_empresa=" & CStr(PCodEmpresa)
                Conexao.Execute XLT_SQL
            End If
        End If

'ATUALIZA VALOR UNITARIO DA SAIDA
        If XLT_TPMOVIMENTO = "S" And XLT_TPDOCUMENTO <> 2 Then
            If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                subAtualizaSaida XLL_CODSAIDA, XLF_CMNACIONAL, XLF_CMINDEXADO, XLB_RECALCULACONSUMO
            End If
        End If

'ATUALIZA VALOR UNITARIO DE ENTRADA CASO SEJA APLICAÇÃO DIRETA ou DOAÇÃO ou TRANSFERÊNCIA
        If XLT_TPMOVIMENTO = "E" And (XLT_TPDOCUMENTO = "0" Or XLT_TPDOCUMENTO = "2" Or XLT_TPDOCUMENTO = "5") Then
            If XLF_VLUNITEMMOV <> XLF_CMNACIONAL Then
                'Não atualiza o valor unitário para primeiro lançamento de INVENTÁRIO
                'e nem de Doação
                If Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "0") And _
                   Not (XLF_CMNACIONAL = 0 And XLT_TPDOCUMENTO = "2") Then
                    SubAtualizaEntrada XLL_CODMOVIMENTO, XLL_CODITEM, XLF_CMNACIONAL
                End If
            End If
        End If
        
        XLO_MOVIMENTOS.MoveNext
    Loop
    XLO_MOVIMENTOS.Close
    Set XLO_MOVIMENTOS = Nothing

'ATUALIZA CUSTO MEDIO DE MATERIAIS QUE NÃO POSUEM MOVIMENTOS
    For XGI_INDICE = 0 To VLX_ITENS.UpperBound(1)
        XLL_CODMATERIAL = VLX_ITENS(XGI_INDICE, 9)
        XLT_NATITEM = VLX_ITENS(XGI_INDICE, 14)
        XLT_SQL = "SELECT COUNT(*) AS EXISTE FROM ConsESTEntradaSaidas WHERE empr_cd_empresa=" & _
              CStr(PCodEmpresa) & " AND CodMaterial=" & XLL_CODMATERIAL
        SubQOpenRecordset XLO_MOVIMENTOS, XLT_SQL, Estatico
        If XLO_MOVIMENTOS.Fields("EXISTE") = 0 Then
            XLT_SQL = "UPDATE ConsESTSaldoMateriaisEMP SET slma_vl_SaldoNormal=0, slma_vl_SaldoDoacao=0, " & _
                      "slma_vl_SaldoConsignacao=0, slma_vl_CustoMedioNacional = 0, " & _
                      "slma_vl_CustoMedioIndexado = 0 WHERE empr_cd_empresa=" & _
                      CStr(PCodEmpresa) & " AND mate_cd_reduzido=" & XLL_CODMATERIAL
            Conexao.Execute XLT_SQL
        End If
        XLO_MOVIMENTOS.Close
        Set XLO_MOVIMENTOS = Nothing
    Next
End Sub
'CONVERTE A QUANTIDADE PARA UNID. DE CONTROLE PADRAO
Public Function FunConverteUnContrPadrao(XLL_MATERIAL As Long, _
                                         XLT_UNFORN As String, _
                                         XLF_QUANT As Double) As Double
                            
    Dim XLT_UNPADRAO As String      'UNIDADE PADRAO
    Dim XLF_FATOR As Double         'FATOR DE CONVERSÃO PARA UNIDADE PADRAO
    Dim XLO_UNIDADE As Object       'QUERY DE INFORMAÇÕES DE UN DOS ITEMS
    Dim XLT_QUERY As String
    
    
    XLT_QUERY = _
    "SELECT " & _
    "    CASE " & _
    "    WHEN (SELECT unfo_cd_UnidadeFornecimento FROM UnidadesFornecimento WHERE mate_cd_Reduzido = " & XLL_MATERIAL & " AND unfo_bl_UnidadePadrao = 'S') <> '" & XLT_UNFORN & "' THEN " & _
    "        " & FunTrataFloat(XLF_QUANT) & " * unfo_vl_UnidadePadrao " & _
    "    ELSE " & _
    "        " & FunTrataFloat(XLF_QUANT) & " " & _
    "    END AS qtd " & _
    "FROM " & _
    "    UnidadesFornecimento " & _
    "WHERE " & _
    "    unfo_cd_UnidadeFornecimento = '" & XLT_UNFORN & "' AND " & _
    "    mate_cd_Reduzido = " & XLL_MATERIAL & " " & _
    "ORDER BY mate_cd_Reduzido"

    'selecao de unidade
    SubQOpenRecordset XLO_UNIDADE, XLT_QUERY, Estatico
    
    FunConverteUnContrPadrao = XLO_UNIDADE!qtd
    
    XLO_UNIDADE.Close
    Set XLO_UNIDADE = Nothing
    
End Function

'CONVERTE A QUANTIDADE PARA UNIDADE DE FORNECIMENTO PADRAO
Public Function FunConverteUnFornPadrao(XLL_CODITEM As Long, _
                                          XLT_UNFORN As String, _
                                          XLF_QUANT As Double) As Double
                            
    Dim XLT_UNFORNEC As String          'UNIDADE PADRAO
    Dim XLF_FTFORNEC As Double          'FATOR DE CONVERSÃO PARA UNIDADE PADRAO
    Dim XLO_UNIDADE As Object           'QUERY DE INFORMAÇÕES DE UN DOS ITEMS

    'selecao de unidade
    XGT_SQL = "SELECT unfo_cd_UnidadeFornecimento, unfo_vl_UnidadeFornecimento FROM UnidadesFornecimento " & _
              " WHERE mate_cd_Reduzido = " & XLL_CODITEM & " AND unfo_bl_UnidadeFornecimento='S' " & _
              " ORDER BY mate_cd_Reduzido"
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    'VERIFICA SE UNIDADE PADRÃO = UNIDADE FORNECIMENTO
    XLT_UNFORNEC = XLO_UNIDADE.Fields("unfo_cd_UnidadeFornecimento")
    If XLT_UNFORNEC <> XLT_UNFORN Then
        XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNFORN & "'"
        XLF_FTFORNEC = XLO_UNIDADE.Fields("unfo_vl_UnidadeFornecimento")
        FunConverteUnFornPadrao = XLF_QUANT * XLF_FTFORNEC
    Else
        FunConverteUnFornPadrao = XLF_QUANT
    End If
    XLO_UNIDADE.Close
End Function
'CONVERTE A QUANTIDADE ENTRE DUAS UNIDADE DE FORNECIMENTO DIFERENTES
Public Function FunConverteUnForn(XLL_CODMATE As Long, _
                                  XLF_QUANT As Double, _
                                  XLT_UNORIGEM As String, _
                                  XLT_UNDESTIN As String) As Double
                                  
    'XLL_CODMATE    CODIGO DO MATERIAL
    'XLF_QUANT      QUANTIDADE
    'XLT_UNORIGEM   UNIDADE DE FORNECIMENTO ORIGEM
    'XLT_UNIDESTINO UNIDADE DE FORNECIMENTO DESTINO
    
    Dim XLO_UNIDADE     As Object
    Dim XLT_UNPADRAO    As String
    Dim XLF_FTPADRAO    As Double
    Dim XLF_FTORIGEM    As Double
    Dim XLF_FTDESTIN    As Double
        
    XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
              " WHERE mate_cd_Reduzido = " & XLL_CODMATE & _
              " ORDER BY mate_cd_Reduzido"

    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    'PEGA AS INFORMAÇÕES DA UNIDADE FORNECIMENTO PADRAO
        XLT_UNPADRAO = XLO_UNIDADE.Fields("unfo_cd_UnidadeFornecimento")
    XLF_FTPADRAO = XLO_UNIDADE.Fields("unfo_vl_UnidadeFornecimento")
    
    'PEGA AS INFORMAÇÕES SOBRE A UNIDADE DE FORNECIMENTO ORIGEM
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNORIGEM & "'"
    If Not XLO_UNIDADE.EOF Then
        XLF_FTORIGEM = XLO_UNIDADE.Fields("unfo_vl_UnidadeFornecimento")
    End If
    
    'PEGA AS INFORMAÇÕES SOBRE A UNIDADE DE FORNECIMENTO DESTINO
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNDESTIN & "'"
    XLF_FTDESTIN = XLO_UNIDADE.Fields("unfo_vl_UnidadeFornecimento")
    
    If XLT_UNORIGEM = XLT_UNPADRAO And XLT_UNDESTIN <> XLT_UNPADRAO Then
        If XLF_FTDESTIN > 0 Then
            XLF_QUANT = XLF_QUANT / XLF_FTDESTIN
        End If
    ElseIf XLT_UNORIGEM <> XLT_UNPADRAO And XLT_UNDESTIN = XLT_UNPADRAO Then
        If XLF_FTORIGEM > 0 Then
            XLF_QUANT = XLF_QUANT * XLF_FTORIGEM
        End If
    ElseIf XLT_UNORIGEM <> XLT_UNPADRAO And XLT_UNDESTIN <> XLT_UNPADRAO Then
        If XLF_FTORIGEM > 0 Then
            XLF_QUANT = XLF_QUANT * XLF_FTORIGEM
        End If
        If XLF_FTDESTIN > 0 Then
            XLF_QUANT = XLF_QUANT / XLF_FTDESTIN
        End If
    End If
    FunConverteUnForn = XLF_QUANT
    XLO_UNIDADE.Close
    Set XLO_UNIDADE = Nothing
End Function

'CONVERTE A QUANTIDADE ENTRE DUAS UNIDADE DE CONTROLE DIFERENTES
Public Function FunConverteUnContr(XLL_CODMATE As Long, _
                                   XLF_QUANT As Double, _
                                   XLT_UNORIGEM As String, _
                                   XLT_UNDESTIN As String) As Double
                                   
    'XLL_CODMATE    CODIGO DO MATERIAL
    'XLF_QUANT      QUANTIDADE
    'XLT_UNORIGEM   UNIDADE DE FORNECIMENTO ORIGEM
    'XLT_UNIDESTINO UNIDADE DE FORNECIMENTO DESTINO
    
    Dim XLO_UNIDADE     As Object
    Dim XLT_UNPADRAO    As String
    Dim XLF_FTPADRAO    As Double
    Dim XLF_FTORIGEM    As Double
    Dim XLF_FTDESTIN    As Double
    If FunNulo(XLT_UNORIGEM) = "" Then
        FunConverteUnContr = XLF_QUANT
        Exit Function
    End If
    
    XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
              " WHERE mate_cd_Reduzido = " & XLL_CODMATE & _
              " ORDER BY mate_cd_Reduzido"
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    'PEGA AS INFORMAÇÕES DA UNIDADE FORNECIMENTO PADRAO
    XLO_UNIDADE.Filter = "unfo_bl_UnidadePadrao='S'"
    XLT_UNPADRAO = XLO_UNIDADE.Fields("unfo_cd_UnidadeFornecimento")
    XLF_FTPADRAO = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
    
    'PEGA AS INFORMAÇÕES SOBRE A UNIDADE DE FORNECIMENTO ORIGEM
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNORIGEM & "'"
    XLF_FTORIGEM = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
    
    'PEGA AS INFORMAÇÕES SOBRE A UNIDADE DE FORNECIMENTO DESTINO
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLT_UNDESTIN & "'"
    XLF_FTDESTIN = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
    
    If XLT_UNORIGEM = XLT_UNPADRAO And XLT_UNDESTIN <> XLT_UNPADRAO Then
        XLF_QUANT = XLF_QUANT / XLF_FTDESTIN
    ElseIf XLT_UNORIGEM <> XLT_UNPADRAO And XLT_UNDESTIN = XLT_UNPADRAO Then
        XLF_QUANT = XLF_QUANT * XLF_FTORIGEM
    ElseIf XLT_UNORIGEM <> XLT_UNPADRAO And XLT_UNDESTIN <> XLT_UNPADRAO Then
        XLF_QUANT = XLF_QUANT * XLF_FTORIGEM
        XLF_QUANT = XLF_QUANT / XLF_FTDESTIN
    End If
    
    FunConverteUnContr = XLF_QUANT
    XLO_UNIDADE.Close
End Function


'RETORNA O VALOR DO FATOR DA UNIDADE DE CONTROLE PADRAO
Public Function FunFatorUnPadrao(XLL_CODMATERIAL As Long, XLL_UNCONVERSAO As String) As Double
        
    Dim XLO_UNIDADE     As Object
    Dim XLF_FTCONVE     As Double
        
    XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
              " WHERE mate_cd_Reduzido = " & XLL_CODMATERIAL & _
              " ORDER BY mate_cd_Reduzido"
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    'PEGA AS INFORMAÇÕES DA UNIDADE PADRAO
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLL_UNCONVERSAO & "'"
    XLF_FTCONVE = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
    
    FunFatorUnPadrao = XLF_FTCONVE
    XLO_UNIDADE.Close
End Function
'RETORNA O VALOR DO FATOR DA UNIDADE DE FORNECIMENTO PADRAO
Public Function FunFatorUnForn(XLL_CODMATERIAL As Long, XLL_UNCONVERSAO As String) As Double
        
    Dim XLO_UNIDADE     As Object
    Dim XLF_FTCONVE     As Double
        
    XGT_SQL = "SELECT * FROM UnidadesFornecimento " & _
              " WHERE mate_cd_Reduzido = " & XLL_CODMATERIAL & _
              " ORDER BY mate_cd_Reduzido"
    SubQOpenRecordset XLO_UNIDADE, XGT_SQL, Estatico
    
    'PEGA AS INFORMAÇÕES DA UNIDADE PADRAO
    XLO_UNIDADE.Filter = "unfo_cd_UnidadeFornecimento='" & XLL_UNCONVERSAO & "'"
    XLF_FTCONVE = XLO_UNIDADE.Fields("unfo_vl_UnidadePadrao")
    
    FunFatorUnForn = XLF_FTCONVE
    XLO_UNIDADE.Close
End Function
'RETORNA MENOR SALDO DE CADA NATUREZA ENTRE A DATA SOLICITADA E A ATUAL
Public Function FunValMenorSaldo(XLT_ALMOXARIFADO As String, _
                                 XLL_CODMATERIAL As Long, _
                                 XLI_TIPOSALDOCM As Integer, _
                                 XLD_DTMOVIMENTO As Date, _
                                 XLF_MENORNORMAL As Double, _
                                 XLF_MENORDOADO As Double, _
                                 XLF_MENORCONSIGNADO As Double) As Double

'PARAMETROS
    'XLT_ALMOXARIFADO   CODIGO DO ALMOXARIFADO
    'XLL_CODMATERIAL    CODIGO DO MATERIAL
    'XLI_TIPOSALDOCM    SELECAO DO TIPO DE SALDO, 1-NORMAL, 2-DOACAO, 3-CONSIGNACAO, _
                                                  4-TODOS
    'XLD_DTMOVIMENTO    DATA LIMITE DE PESQUISA
    'XLF_MENORCOMPRADO, XLF_MENORDOADO, XLF_MENORCONSIGNADO serão passados para
    'serem alterados e retornar o valor para a rotina que chamou

'VARIAVEIS
    Dim XLO_SALDO           As ADODB.Recordset
    Dim XLF_SALDO           As Double
    Dim XLF_SALDONORMAL     As Double
    Dim XLF_SALDODOADO      As Double
    Dim XLF_SALDOCONSIGNADO As Double
    Dim XLF_MENORSALDO      As Double
    Dim XLF_SALDODIA        As Double
    Dim XLT_CONDICAO        As String
    
    XGT_SQL = "SELECT " & _
                "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0)) as SaldoTotal, " & _
                "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                              "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                           "WHEN 'S' THEN " & _
                              "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
                           "END),0)) as SaldoNormal, " & _
                "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                              "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                           "WHEN 'S' THEN " & _
                              "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
                           "END),0)) as SaldoDoado, " & _
                "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                              "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                           "WHEN 'S' THEN " & _
                              "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
                           "END),0)) as SaldoConsignado " & _
              "FROM ConsESTSaldoData " & _
              "WHERE cere_cd_pcr = '" & XLT_ALMOXARIFADO & "' AND " & _
                    "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
                    "Movimento <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd)
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
    XLF_SALDO = XLO_SALDO!Saldototal
    XLF_SALDONORMAL = XLO_SALDO!SaldoNormal
    XLF_SALDODOADO = XLO_SALDO!SaldoDoado
    XLF_SALDOCONSIGNADO = XLO_SALDO!SaldoConsignado
    XLF_MENORSALDO = XLO_SALDO!Saldototal
    XLF_MENORNORMAL = XLO_SALDO!SaldoNormal
    XLF_MENORDOADO = XLO_SALDO!SaldoDoado
    XLF_MENORCONSIGNADO = XLO_SALDO!SaldoConsignado
    XLO_SALDO.Close
    Set XLO_SALDO = Nothing
    
    'Checar menor saldo no periodo
    XLT_CONDICAO = ""
    If XLI_TIPOSALDOCM = 1 Then
        XLT_CONDICAO = " AND Natureza='N' "
    ElseIf XLI_TIPOSALDOCM = 2 Then
        XLT_CONDICAO = " AND Natureza='D' "
    ElseIf XLI_TIPOSALDOCM = 3 Then
        XLT_CONDICAO = " AND Natureza='C' "
    End If
    
    'VERIFICAR DIARIAMENTE QUAL É O MENOR SALDO
    
    XGT_SQL = "SELECT Movimento, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0)) as SaldoTotal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoNormal, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoDoado, " & _
            "convert(decimal(18,4),isnull(sum(case tipo WHEN 'E' THEN " & _
                          "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                       "WHEN 'S' THEN " & _
                          "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
                       "END),0)) as SaldoConsignado " & _
          "FROM ConsESTSaldoData " & _
          "WHERE cere_cd_pcr = '" & XLT_ALMOXARIFADO & "' AND " & _
                "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
                "Movimento > " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd) & " " & _
                XLT_CONDICAO & _
          "GROUP BY Movimento " & _
          "ORDER BY Movimento "
         
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
    If Not XLO_SALDO.EOF Then
        XLO_SALDO.MoveFirst
        Do While Not XLO_SALDO.EOF
            XLF_SALDONORMAL = XLF_SALDONORMAL + XLO_SALDO!SaldoNormal
            XLF_SALDODOADO = XLF_SALDODOADO + XLO_SALDO!SaldoDoado
            XLF_SALDOCONSIGNADO = XLF_SALDOCONSIGNADO + XLO_SALDO!SaldoConsignado
            XLF_SALDO = XLF_SALDO + XLO_SALDO!Saldototal
            If XLF_SALDONORMAL < XLF_MENORNORMAL Then
                XLF_MENORNORMAL = XLF_SALDONORMAL
            End If
            If XLF_SALDODOADO < XLF_MENORDOADO Then
                XLF_MENORDOADO = XLF_SALDODOADO
            End If
            If XLF_SALDOCONSIGNADO < XLF_MENORCONSIGNADO Then
                XLF_MENORCONSIGNADO = XLF_SALDOCONSIGNADO
            End If
            If XLF_SALDO < XLF_MENORSALDO Then
                XLF_MENORSALDO = XLF_SALDO
            End If
            XLO_SALDO.MoveNext
        Loop
    End If
    
    If XLI_TIPOSALDOCM = 1 Then
        If XLF_MENORNORMAL = -0.0001 Or XLF_MENORNORMAL = 0.0001 Then
            XLF_MENORNORMAL = 0
        End If
        FunValMenorSaldo = XLF_MENORNORMAL
    ElseIf XLI_TIPOSALDOCM = 2 Then
        If XLF_MENORDOADO = -0.0001 Or XLF_MENORDOADO = 0.0001 Then
            XLF_MENORDOADO = 0
        End If
        FunValMenorSaldo = XLF_MENORDOADO
    ElseIf XLI_TIPOSALDOCM = 3 Then
        If XLF_MENORCONSIGNADO = -0.0001 Or XLF_MENORCONSIGNADO = 0.0001 Then
            XLF_MENORNORMAL = 0
        End If
        FunValMenorSaldo = XLF_MENORCONSIGNADO
    ElseIf XLI_TIPOSALDOCM = 4 Then
        If XLF_MENORNORMAL = -0.0001 Or XLF_MENORNORMAL = 0.0001 Then
            XLF_MENORNORMAL = 0
        End If
        If XLF_MENORDOADO = -0.0001 Or XLF_MENORDOADO = 0.0001 Then
            XLF_MENORDOADO = 0
        End If
        If XLF_MENORCONSIGNADO = -0.0001 Or XLF_MENORCONSIGNADO = 0.0001 Then
            XLF_MENORNORMAL = 0
        End If
        FunValMenorSaldo = XLF_MENORNORMAL + XLF_MENORDOADO + XLF_MENORCONSIGNADO
    End If
    XLO_SALDO.Close
    Set XLO_SALDO = Nothing

End Function

'RETORNA SALDO E CUSTO MEDIO DO MATERIAL
Public Function FunValSaldoCMMaterial(XLT_ALMOXARIFADO As String, _
                                      XLL_CODMATERIAL As Long, _
                                      XLI_TIPOSALDOCM As Integer, _
                                      XLD_DTMOVIMENTO As Date) As Double

'PARAMETROS
    'XLT_ALMOXARIFADO   CODIGO DO ALMOXARIFADO
    'XLL_CODMATERIAL    CODIGO DO MATERIAL
    'XLI_TIPOSALDOCM    SELECAO DO TIPO DE SALDO, 1-NORMAL, 2-DOACAO, 3-CONSIGNACAO, _
                                                  4-TODOS, 5 CM NACIONAL, 6- CM INDEXADO
    'XLD_DTMOVIMENTO    DATA LIMITE DE PESQUISA

'VARIAVEIS
    Dim XLO_SALDO           As ADODB.Recordset
    Dim XLF_SALDO           As Double
    Dim XLT_SQL             As String
    Dim XLL_MOEDA           As Long
    Dim XLT_CONSULTA        As String
    
    If XLI_TIPOSALDOCM = 1 Or XLI_TIPOSALDOCM = 2 Or XLI_TIPOSALDOCM = 3 Or XLI_TIPOSALDOCM = 4 Then
        XGT_SQL = "SELECT " & _
                    "isnull(sum(case tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (-1*QtdFinal) END),0) as SaldoTotal, " & _
                    "isnull(sum(case tipo WHEN 'E' THEN " & _
                                  "(case Natureza WHEN 'N' THEN QtdFinal ELSE 0 END) " & _
                               "WHEN 'S' THEN " & _
                                  "(case Natureza WHEN 'N' THEN (-1*QtdFinal) ELSE 0 END) " & _
                               "END),0) as SaldoNormal, " & _
                    "isnull(sum(case tipo WHEN 'E' THEN " & _
                                  "(case Natureza WHEN 'D' THEN QtdFinal ELSE 0 END) " & _
                               "WHEN 'S' THEN " & _
                                  "(case Natureza WHEN 'D' THEN (-1*QtdFinal) ELSE 0 END) " & _
                               "END),0) as SaldoDoado, " & _
                    "isnull(sum(case tipo WHEN 'E' THEN " & _
                                  "(case Natureza WHEN 'C' THEN QtdFinal ELSE 0 END) " & _
                               "WHEN 'S' THEN " & _
                                  "(case Natureza WHEN 'C' THEN (-1*QtdFinal) ELSE 0 END) " & _
                               "END),0) as SaldoConsignado " & _
                  "FROM ConsESTSaldoData " & _
                  "WHERE cere_cd_pcr = '" & XLT_ALMOXARIFADO & "' AND " & _
                        "mate_cd_reduzido = " & CStr(XLL_CODMATERIAL) & " AND " & _
                        "Movimento <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd)
        SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
        If XLI_TIPOSALDOCM = 1 Then
            XLF_SALDO = XLO_SALDO!SaldoNormal
        ElseIf XLI_TIPOSALDOCM = 2 Then
            XLF_SALDO = XLO_SALDO!SaldoDoado
        ElseIf XLI_TIPOSALDOCM = 3 Then
            XLF_SALDO = XLO_SALDO!SaldoConsignado
        ElseIf XLI_TIPOSALDOCM = 4 Then
            XLF_SALDO = XLO_SALDO!Saldototal
        End If
        XLO_SALDO.Close
        Set XLO_SALDO = Nothing
    Else
        '----------------------------
        If XLI_TIPOSALDOCM = 6 Then
            XLT_SQL = "SELECT moed_cd_CodMoeda,moed_tx_indexacao FROM Moedas WHERE moed_tx_padrao = 'S'"
            SubQOpenRecordset XLO_SALDO, XLT_SQL, Estatico
            If Not XLO_SALDO.EOF Then
                XLL_MOEDA = XLO_SALDO!moed_cd_CodMoeda
            Else
                XLL_MOEDA = 0
            End If
            XLT_CONSULTA = "ConsESTRelBalancoGeralSM"
            If XLL_MOEDA <> 0 Then
                If XLO_SALDO!moed_tx_indexacao = "D" Then
                    XLT_CONSULTA = "ConsESTRelBalancoGeral"
                Else
                    XLT_CONSULTA = "ConsESTRelBalancoGeralMes"
                End If
            End If
            XLO_SALDO.Close
            'Fazer consulta para calcular o custo médio desde o início até a data
            'XLT_SQL = "SELECT mate_cd_reduzido, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0) AS TotQTDE, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN (- 1 * QtdFinal*valorunitario/cota_vl_valor) END), 0) AS TotVALOR " & _
                      "FROM " & XLT_CONSULTA & " " & _
                      "WHERE " & _
                        "(NatOperacao <> '7') AND " & _
                        "((Tipo = 'S' AND CodPcrOrigem= '" & XLT_ALMOXARIFADO & "')  OR " & _
                        " (Tipo = 'E' AND CodPcrDestino= '" & XLT_ALMOXARIFADO & "')) AND " & _
                        "Data <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd) & " AND " & _
                        "(mate_cd_Reduzido=" & CStr(XLL_CODMATERIAL) & ") "
                        
            XLT_SQL = "SELECT " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0) AS TotQTDE, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN (- 1 * QtdFinal*valorunitario/cota_vl_valor) END), 0) AS TotVALOR " & _
                      "FROM " & XLT_CONSULTA & " " & _
                      "WHERE " & _
                        "(NatOperacao <> '7') AND " & _
                        "((Tipo = 'S' AND CodPcrOrigem= '" & XLT_ALMOXARIFADO & "')  OR " & _
                        " (Tipo = 'E' AND CodPcrDestino= '" & XLT_ALMOXARIFADO & "')) AND " & _
                        "Data <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd) & " AND " & _
                        "(mate_cd_Reduzido=" & CStr(XLL_CODMATERIAL) & ") "
                        
            If XLL_MOEDA <> 0 Then
                XLT_SQL = XLT_SQL & "AND moed_cd_CodMoeda = " & CStr(XLL_MOEDA) & " "
            End If
            'XLT_SQL = XLT_SQL & "GROUP BY mate_cd_reduzido "
            SubQOpenRecordset XLO_SALDO, XLT_SQL, Estatico
            If Not XLO_SALDO.EOF Then
                If XLO_SALDO.Fields("TotQTDE") > 0 Then
                    XLF_SALDO = CDbl(XLO_SALDO.Fields("TotValor")) / XLO_SALDO.Fields("TotQTDE")
                Else
                    XLF_SALDO = 0
                End If
            Else
                XLF_SALDO = 0
            End If
            XLO_SALDO.Close
            Set XLO_SALDO = Nothing
            
        Else
            'Fazer consulta para calcular o custo médio desde o início até a data
            'XLT_SQL = "SELECT mate_cd_reduzido, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0) AS TotQTDE, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN (- 1 * QtdFinal*valorunitario/cota_vl_valor) END), 0) AS TotVALOR " & _
                      "FROM ConsESTRelBalancoGeralSM " & _
                      "WHERE " & _
                        "(ConsESTRelBalancoGeralSM.NatOperacao <> '7') AND " & _
                        "((Tipo = 'S' AND ConsESTRelBalancoGeralSM.CodPcrOrigem= '" & XLT_ALMOXARIFADO & "')  OR " & _
                        " (Tipo = 'E' AND ConsESTRelBalancoGeralSM.CodPcrDestino= '" & XLT_ALMOXARIFADO & "')) AND " & _
                        "ConsESTRelBalancoGeralSM.Data <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd) & " AND " & _
                        "(ConsESTRelBalancoGeralSM.mate_cd_Reduzido=" & CStr(XLL_CODMATERIAL) & ")" & _
                      " GROUP BY mate_cd_reduzido "
                      
            XLT_SQL = "SELECT " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal WHEN 'S' THEN (- 1 * QtdFinal) END), 0) AS TotQTDE, " & _
                        "isnull(SUM(CASE tipo WHEN 'E' THEN QtdFinal*valorunitario/cota_vl_valor WHEN 'S' THEN (- 1 * QtdFinal*valorunitario/cota_vl_valor) END), 0) AS TotVALOR " & _
                      "FROM ConsESTRelBalancoGeralSM " & _
                      "WHERE " & _
                        "(ConsESTRelBalancoGeralSM.NatOperacao <> '7') AND " & _
                        "((Tipo = 'S' AND ConsESTRelBalancoGeralSM.CodPcrOrigem= '" & XLT_ALMOXARIFADO & "')  OR " & _
                        " (Tipo = 'E' AND ConsESTRelBalancoGeralSM.CodPcrDestino= '" & XLT_ALMOXARIFADO & "')) AND " & _
                        "ConsESTRelBalancoGeralSM.Data <= " & FunNuloData(XLD_DTMOVIMENTO, NomeSgbd) & " AND " & _
                        "(ConsESTRelBalancoGeralSM.mate_cd_Reduzido=" & CStr(XLL_CODMATERIAL) & ")"
                                           
            SubQOpenRecordset XLO_SALDO, XLT_SQL, Estatico
            If Not XLO_SALDO.EOF Then
                If XLO_SALDO.Fields("TotQTDE") > 0 Then
                    XLF_SALDO = CDbl(XLO_SALDO.Fields("TotValor")) / XLO_SALDO.Fields("TotQTDE")
                Else
                    XLF_SALDO = 0
                End If
            Else
                XLF_SALDO = 0
            End If
            XLO_SALDO.Close
            Set XLO_SALDO = Nothing
        End If
        
        '----------------------------
'        XGT_SQL = "SELECT * FROM SaldoMateriais WHERE cere_cd_Pcr='" & _
'                  XLT_ALMOXARIFADO & "' AND mate_cd_Reduzido=" & _
'                  XLL_CODMATERIAL
'        SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
'        If XLO_SALDO.EOF Then
'            FunValSaldoCMMaterial = 0
'        Else
'            If XLI_TIPOSALDOCM = 5 Then
'                XLF_SALDO = CDbl(XLO_SALDO.Fields("slma_vl_CustoMedioNacional"))
'            ElseIf XLI_TIPOSALDOCM = 6 Then
'                XLF_SALDO = CDbl(XLO_SALDO.Fields("slma_vl_CustoMedioIndexado"))
'            End If
'        End If
    End If
    FunValSaldoCMMaterial = XLF_SALDO
'    XLO_SALDO.Close
End Function


'RETORNA O SALDO DO MATERIAL EM UMA DATA ESPECIFICA
Public Function FunSaldoData(XLT_ALMOXARIFADO As String, _
                        XLL_MATERIAL As Long, _
                        XLT_Natureza As String, _
                        XLD_DATA As Date) As Double
'parametros
    'XLT_ALMOXARIFADO   ALMOXARIFADO
    'XLL_MATERIAL       CODIGO DO MATERIAL
    'XLT_NATUREZA       NATUREZA DO MATERIAL
    'XLD_DATA           DATA DO MOVIMENTO
    
'VARIAVEIS
    Dim XLF_SALDO As Double
    
    'OBJETO
    Dim XLO_SALDO As ADODB.Recordset
    
    XGT_SQL = "SELECT * FROM ConsESTSaldoData WHERE cere_cd_Pcr='" & _
              XLT_ALMOXARIFADO & "' AND mate_cd_Reduzido=" & XLL_MATERIAL & _
              " AND Natureza='" & XLT_Natureza & _
              "' AND Movimento <=" & FunNuloData(Format(XLD_DATA, "DD/MM/YYYY"), NomeSgbd) & _
              " ORDER BY cere_cd_Pcr, mate_cd_Reduzido, Natureza DESC, Tipo" & _
              " " & _
              " "
    SubQOpenRecordset XLO_SALDO, XGT_SQL, Estatico
    If Not XLO_SALDO.EOF Then
        Do While Not XLO_SALDO.EOF
            If XLO_SALDO!Tipo = "E" Then
                XLF_SALDO = XLF_SALDO + FunConverteUnContrPadrao(XLL_MATERIAL, _
                                        XLO_SALDO!Unidade, XLO_SALDO!QUANTIDADE)
            Else
                XLF_SALDO = XLF_SALDO - FunConverteUnContrPadrao(XLL_MATERIAL, _
                                        XLO_SALDO!Unidade, XLO_SALDO!QUANTIDADE)
            End If
            XLO_SALDO.MoveNext
        Loop
        FunSaldoData = XLF_SALDO
    Else
        FunSaldoData = 0
    End If
    XLO_SALDO.Close
    Set XLO_SALDO = Nothing
    
End Function

Public Sub SubAjustaTelaLocQualiEst()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.TDBGrid1.Top = 20
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - Formulario.cboLocalizar.Height - Formulario.CboAlmoxarifado.Height - 150
    Formulario.lblLocalizar.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.cboLocalizar.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.LblAlmoxarifado.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + Formulario.cboLocalizar.Height + 50
    Formulario.CboAlmoxarifado.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + Formulario.cboLocalizar.Height + 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + Formulario.cboLocalizar.Height + Formulario.CboAlmoxarifado.Height + 100
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
End Sub
Sub SubAjustaPainelCategoria(XLL_CODCATEGORIA As String, _
                             XLI_NIVEIS As Integer)
    Dim XLI_X           As Integer
    Dim XLI_CONTA       As Integer
    Dim XLT_GRUPO       As String
    Dim XLT_CARACTER    As String
    Dim XLO_CATEGORIAS  As ADODB.Recordset
    Dim XLT_CATCONSULTA As String
        
    XLL_CODCATEGORIA = Trim(XLL_CODCATEGORIA)
    If Len(XLL_CODCATEGORIA) > 0 Then
        XLT_GRUPO = ""
        XLI_CONTA = 1
        For XLI_X = 1 To Len(XLL_CODCATEGORIA)
            XLT_CARACTER = Mid(XLL_CODCATEGORIA, XLI_X, 1)
            If XLT_CARACTER <> "." Then
                XLT_GRUPO = XLT_GRUPO + XLT_CARACTER
            End If
            If (XLT_CARACTER = "." And XLI_CONTA < XLI_NIVEIS) Or XLI_X = Len(XLL_CODCATEGORIA) Then
                XLT_CATCONSULTA = Format(XLT_GRUPO, "!" & Replace(pCategoriaMascara, "9", "@"))
                XGT_SQL = funTrataSql("SELECT cate_tx_descricao FROM Categorias WHERE cate_cd_Estruturado = '" & XLT_CATCONSULTA & "'")
                SubQOpenRecordset XLO_CATEGORIAS, XGT_SQL, Estatico
                If Not XLO_CATEGORIAS.EOF Then
                    Formulario.LblCategoria(XLI_CONTA - 1) = XLO_CATEGORIAS!cate_tx_descricao
                Else
                    Formulario.LblCategoria(XLI_CONTA - 1) = ""
                End If
                XLO_CATEGORIAS.Close
                Set XLO_CATEGORIAS = Nothing
                XLI_CONTA = XLI_CONTA + 1
            End If
        Next
    Else
        For XLI_X = 1 To XLI_NIVEIS
            Formulario.LblCategoria(XLI_X - 1) = ""
        Next
    End If
    
End Sub
Public Sub SubInclusaoSalCMSaida(XLL_CODSAIDA As Long, _
                                 XLL_ALMOXARIFADO As String)
'parametros
    'VLX_ITENS          ARMAZENA LISTA DOS ITENS QUE SOFRERAM ALTERAÇÃO
    'XLL_ALMOXARIFADO   ARMAZENA O CODIGO DO ALMOXARIFADO
    
'VARIAVEIS
    Dim XLL_CODITEM     As Long             'ARMAZENA O CODIGO DO MATERIAL
    Dim XLT_UNFORNECIME As String           'ARMAZENA O CODIGO DA UNIDADE DE FORNECIMENTO
    Dim XLF_VLQTNORMAL  As Double           'ARMAZENA A QUANTIDADE NORMAL RETIRADA
    Dim XLF_VLQTDOACAO  As Double           'ARMAZENA A QUANTIDADE DOACAO RETIRADA
    Dim XLF_VLQTCONSIG  As Double           'ARMAZENA A QUANTIDADE CONSIGNACAO RETIRADA
    Dim XLO_CMSALDO     As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM
    Dim XLO_MOVIMENTOS  As ADODB.Recordset  'QUERY COM MOVIMENTO DE MATERIAIS
    Dim XLO_ITSAIDA     As ADODB.Recordset  'QUERY QUE ARMAZENA OS ITENS DE SAIDA
    Dim XLT_NATITEM     As String           'Natureza do item

    'CALCULO DO CUSTO MEDIO E SALDO
   ' XGT_SQL = "SELECT slma_vl_SaldoNormal, slma_vl_SaldoDoacao, slma_vl_SaldoConsignacao, " & _
   '           "       slma_vl_CustoMedioNacional, slma_vl_CustoMedioIndexado, mate_cd_Reduzido, " & _
   '           "       cere_cd_Pcr FROM SaldoMateriais WHERE cere_cd_Pcr='" & XLL_ALMOXARIFADO & "'"
   ' SubQOpenRecordset XLO_CMSALDO, XGT_SQL, Dinamico
    
    XGT_SQL = "SELECT mate_cd_Reduzido,unfo_cd_UnidadeFornecimento" & _
      ",itsa_cd_NaturezaItem,itsa_vl_QuantSaida FROM ItensSaida WHERE sama_nr_Ordem = " & XLL_CODSAIDA
    SubQOpenRecordset XLO_ITSAIDA, XGT_SQL, Estatico
    
    Do While Not XLO_ITSAIDA.EOF
        XLL_CODITEM = XLO_ITSAIDA!mate_cd_Reduzido.Value      'CODIGO DO MATERIAL
        XLT_UNFORNECIME = FunNulo(XLO_ITSAIDA!unfo_cd_UnidadeFornecimento.Value)  'UN FORNECIMENTO
        XLT_NATITEM = XLO_ITSAIDA!itsa_cd_NaturezaItem.Value
        XLF_VLQTNORMAL = 0      'QTA NORMAL DO MATERIAL
        XLF_VLQTDOACAO = 0      'QTA DOAÇÃO DO MATERIAL
        XLF_VLQTCONSIG = 0      'QTA CONSIGNACAO DO MATERIAL
        If XLT_NATITEM = "C" Then
            XLF_VLQTCONSIG = XLO_ITSAIDA!itsa_vl_QuantSaida.Value
        ElseIf XLT_NATITEM = "D" Then
            XLF_VLQTDOACAO = XLO_ITSAIDA!itsa_vl_QuantSaida.Value
        Else
            XLF_VLQTNORMAL = XLO_ITSAIDA!itsa_vl_QuantSaida.Value
        End If
                    
        'CONVERTE QUANTIDADE PARA UNIDADE DE CONTROLE
        XLF_VLQTNORMAL = FunConverteUnContrPadrao(XLL_CODITEM, XLT_UNFORNECIME, XLF_VLQTNORMAL)
        XLF_VLQTDOACAO = FunConverteUnContrPadrao(XLL_CODITEM, XLT_UNFORNECIME, XLF_VLQTDOACAO)
        XLF_VLQTCONSIG = FunConverteUnContrPadrao(XLL_CODITEM, XLT_UNFORNECIME, XLF_VLQTCONSIG)
                    
        'PEGA INFORMAÇÕES DO SALMO DE CM
        'XLO_CMSALDO.Filter = "mate_cd_Reduzido=" & XLL_CODITEM
        'XLO_CMSALDO!slma_vl_SaldoNormal = CDbl(FunNuloVal(XLO_CMSALDO!slma_vl_SaldoNormal)) - XLF_VLQTNORMAL
        'XLO_CMSALDO!slma_vl_SaldoDoacao = CDbl(FunNuloVal(XLO_CMSALDO!slma_vl_SaldoDoacao)) - XLF_VLQTDOACAO
        'XLO_CMSALDO!slma_vl_SaldoConsignacao = CDbl(FunNuloVal(XLO_CMSALDO!slma_vl_SaldoConsignacao)) - XLF_VLQTCONSIG
        'XLO_CMSALDO.Update
        'XLO_CMSALDO.Close
        'XLO_CMSALDO.Open
        
        XGT_SQL = "UPDATE SaldoMateriais SET " & _
                  "slma_vl_SaldoNormal=slma_vl_SaldoNormal - " & FunTrataFloat(XLF_VLQTNORMAL) & _
                  " ,slma_vl_SaldoDoacao=slma_vl_SaldoDoacao - " & FunTrataFloat(XLF_VLQTDOACAO) & _
                  " ,slma_vl_SaldoConsignacao=slma_vl_SaldoConsignacao - " & FunTrataFloat(XLF_VLQTCONSIG) & _
                  " WHERE cere_cd_Pcr= '" & XLL_ALMOXARIFADO & "'" & _
                  " AND mate_cd_Reduzido=" & XLL_CODITEM
                    
        Conexao.Execute XGT_SQL
        
        XLO_ITSAIDA.MoveNext
    Loop
End Sub

Public Sub subAtualizaSaida(XLL_CODITEMSAIDA As Long, _
                            XLF_VLCMNACIONAL As Double, _
                            XLF_VLCMINDEXADO As Double, _
                            XLB_RECALCULACONSUMO As Boolean)
'parametros
    'XLL_CODITEMSAIDA   cod do item de saida
    'XLF_VLCMNACIONAL   valor do custo medio
    'XLF_VLCMINDEXADO   valor do custo medio indexado

'VARIAVEIS
    Dim XLO_ATUASAIDA       As ADODB.Recordset
    Dim XLF_VLSAIDAATUAL    As Double
    Dim XLF_VLSAIDANOVO     As Double
    Dim XLL_CODSAIDA        As Long
    Dim XLF_VLITEMATUAL     As Double
    Dim XLF_VLITEMNOVO      As Double
    Dim XLL_CODMATERIAL     As Long
    Dim XLT_UNIDADE         As String
    Dim XLF_QUANTIDADE      As Double
    Dim XLF_QUANTPADRAO     As Double
    Dim XLF_FATOR           As Double
    Dim XLF_VLCMN           As Double
    
    
    Dim VLX_CONTCAT         As New XArray
    Dim XLF_VLITEM          As Double
    Dim XLT_CONTAESTOQUE    As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLI_CATEGORIA       As Integer
    Dim XLI_X               As Integer
    Dim XLT_HISTORICO       As String
    Dim XLD_DATA            As Date
    Dim XLO_CHECK           As ADODB.Recordset
    Dim XLI_LOTE            As Integer
    Dim XLI_LANCAMENTO      As Integer
    Dim XLT_PCR             As String
    Dim XLB_TESTA           As Boolean
    Dim XLT_CATEGORIA       As String
    
'=======================================================================================================================
'SELECIONA OS DADOS TOTAIS DA SAIDA
    'XGT_SQL = "SELECT SaidaMateriais.sama_nr_Ordem AS CodSaida, * FROM SaidaMateriais, ItensSaida WHERE " & _
              "SaidaMateriais.sama_nr_Ordem=ItensSaida.sama_nr_Ordem AND " & _
              "ItensSaida.itsa_cd_Codigo=" & XLL_CODITEMSAIDA
              
    XGT_SQL = "SELECT SaidaMateriais.sama_nr_Ordem AS CodSaida,sama_vl_TotalSaida," & _
              " itsa_vl_QuantSaida,itsa_vl_Unitario,mate_cd_Reduzido," & _
              " unfo_cd_UnidadeFornecimento, cere_cd_PcrDestino, sama_nr_Requisicao, cere_tx_Descricao " & _
              " FROM SaidaMateriais, ItensSaida, CentroResultados WHERE " & _
              " SaidaMateriais.sama_nr_Ordem=ItensSaida.sama_nr_Ordem AND " & _
              " SaidaMateriais.cere_cd_PcrDestino = CentroResultados.cere_cd_pcr AND " & _
              " ItensSaida.itsa_cd_Codigo=" & XLL_CODITEMSAIDA
              
    SubQOpenRecordset XLO_ATUASAIDA, XGT_SQL, Estatico
    XLL_CODSAIDA = XLO_ATUASAIDA!CodSaida
    XLF_VLSAIDAATUAL = XLO_ATUASAIDA!sama_vl_TotalSaida
    XLF_QUANTIDADE = XLO_ATUASAIDA!itsa_vl_QuantSaida
    XLF_VLITEMATUAL = XLO_ATUASAIDA!itsa_vl_Unitario
    XLL_CODMATERIAL = XLO_ATUASAIDA!mate_cd_Reduzido
    XLT_UNIDADE = XLO_ATUASAIDA!unfo_cd_UnidadeFornecimento
    XLT_PCR = "'" & XLO_ATUASAIDA!cere_cd_PcrDestino & "'"
    XLT_HISTORICO = "Consumo (" & XLO_ATUASAIDA!cere_tx_descricao & ") RM " & XLO_ATUASAIDA!sama_nr_Requisicao
    XLO_ATUASAIDA.Close
    Set XLO_ATUASAIDA = Nothing
    
'=======================================================================================================================
'ATUALIZA VALOR UNITARIO DO ITEM
    If funUnPadrao(XLL_CODMATERIAL) = XLT_UNIDADE Then
        XLF_FATOR = 1
    Else
        XLF_QUANTPADRAO = FunConverteUnContrPadrao(XLL_CODMATERIAL, XLT_UNIDADE, XLF_QUANTIDADE)
        XLF_FATOR = XLF_QUANTPADRAO / XLF_QUANTIDADE
    End If
    XGT_SQL = "UPDATE ItensSaida " & _
              "SET itsa_vl_Unitario = " & FunTrataFloat(FunNuloVal(XLF_VLCMNACIONAL * XLF_FATOR)) & _
              ",   itsa_vl_CustoIndexador = " & FunTrataFloat(FunNuloVal(XLF_VLCMINDEXADO * XLF_FATOR)) & _
              " WHERE itsa_cd_Codigo = " & XLL_CODITEMSAIDA
    Conexao.Execute XGT_SQL
    
'=======================================================================================================================
'ATUALIZA VALOR TOTAL DA SAIDA
    
    'XGT_SQL = "SELECT * FROM itensSaida WHERE sama_nr_Ordem = " & XLL_CODSAIDA
    
    XGT_SQL = "SELECT itsa_vl_QuantSaida, itsa_vl_Unitario, itensSaida.mate_cd_Reduzido, " & _
              " unfo_cd_UnidadeFornecimento, itsa_dt_movimento, cate_cd_Categoria" & _
              " FROM itensSaida, Materiais " & _
              " WHERE ItensSaida.mate_cd_Reduzido = Materiais.mate_cd_Reduzido AND " & _
              " sama_nr_Ordem = " & XLL_CODSAIDA
              
    SubQOpenRecordset XLO_ATUASAIDA, XGT_SQL, Estatico
    XLT_CATEGORIA = Str(XLO_ATUASAIDA!cate_cd_categoria)
    XLF_VLSAIDANOVO = 0
    If Not XLO_ATUASAIDA.EOF Then
        XLO_ATUASAIDA.MoveFirst
        
        Do While Not XLO_ATUASAIDA.EOF
            XLF_QUANTIDADE = XLO_ATUASAIDA!itsa_vl_QuantSaida
            XLF_VLITEMATUAL = XLO_ATUASAIDA!itsa_vl_Unitario
            XLL_CODMATERIAL = XLO_ATUASAIDA!mate_cd_Reduzido
            XLT_UNIDADE = XLO_ATUASAIDA!unfo_cd_UnidadeFornecimento
            XLT_CATEGORIA = Str(XLO_ATUASAIDA!cate_cd_categoria)
            XLF_VLSAIDANOVO = XLF_VLSAIDANOVO + (XLF_QUANTIDADE * XLF_VLITEMATUAL)
            XLD_DATA = XLO_ATUASAIDA!itsa_dt_Movimento
            XLO_ATUASAIDA.MoveNext
            
            '*********************RECALCULO DO CONSUMO****************************
            If XLB_RECALCULACONSUMO Then
                'DISTRIBUIÇÃO
                'SELECIONA A CONTA DA CATEGORIA DO MATERIAL E GRAVA NO VETOR
                VLX_CONTCAT.ReDim 0, 0, 0, 2
                
                'SELECIONA O VALOR DO ITEM NA NOTA
                XLF_VLITEM = (XLF_QUANTIDADE * XLF_VLITEMATUAL)
                
    
                If IsDate(XLD_DATA) Then
                    XLT_CONTAESTOQUE = ""
                    XLT_CONTAAPLICACAO = ""
                    XLB_TESTA = funChecaCategoria(XLT_CATEGORIA, XLT_CONTAESTOQUE, XLT_CONTAAPLICACAO, "C")
                    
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
            End If
            '********************FIM DO RECALCULO DO CONSUMO **********************
        Loop
    End If
    
    XLO_ATUASAIDA.Close
    Set XLO_ATUASAIDA = Nothing
    
    'XLF_VLSAIDAATUAL = XLF_VLSAIDAATUAL - (XLF_QUANTIDADE * XLF_VLITEMATUAL)
    'XLF_VLSAIDANOVO = XLF_VLSAIDAATUAL + (XLF_VLCMNACIONAL * XLF_FATOR)
    XGT_SQL = "UPDATE SaidaMateriais " & _
             "SET sama_vl_TotalSaida = " & FunTrataFloat(FunNuloVal(XLF_VLSAIDANOVO)) & _
             " WHERE sama_nr_Ordem = " & XLL_CODSAIDA
    Conexao.Execute XGT_SQL
     
    '*********************ATUALIZA VALOR NA CONTABILIDADE****************************
    If XLB_RECALCULACONSUMO Then
        'Só contabiliza se o tipo de contabilização for Base Provisão
        If XGT_TIPOEXPORTACAO = "PC" Then
            If funMesFechado(XLD_DATA) = "A" Then
                'Apagar os Lançamentos contábeis relacionados com esta NF para gravar novos
                'EC - Estoque Consumo
                XGT_SQL = "DELETE FROM Lancamentos " & _
                            "WHERE lanc_cd_Estoque = " & CStr(XLL_CODSAIDA) & " AND " & _
                                  "lanc_tx_Origem = 'EC' AND " & _
                                  "empr_cd_empresa = " & CStr(PCodEmpresa)
                Conexao.Execute XGT_SQL
                        
                'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
                'Origem = EC - Estoque Consumo
                XGT_SQL = "SELECT * FROM Lancamentos " & _
                          "WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & " AND " & _
                                "lanc_tx_origem = 'EC' AND " & _
                                "empr_cd_empresa = " & CStr(PCodEmpresa) & _
                         " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
                SubQOpenRecordset XLO_CHECK, XGT_SQL, Estatico
                If XLO_CHECK.EOF Then
                    XLI_LOTE = (FunDefinirUltimoLote(XLD_DATA))
                    XLI_LANCAMENTO = 0
                Else
                    XLI_LOTE = XLO_CHECK!lanc_nr_lote
                    XLI_LANCAMENTO = XLO_CHECK!lanc_cd_lanc
                End If
                
                'Gravação dos Lançamentos
                If VLX_CONTCAT(0, 0) <> Empty Then
                    For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                        XLI_LANCAMENTO = funDefinirCodigoLanc(XLD_DATA, XLI_LOTE)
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
                                        FunNuloData(XLD_DATA, NomeSgbd) & ", " & _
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
                                        CStr(XLL_CODSAIDA) & _
                                        ")"
                        Conexao.Execute XGT_SQL
                    Next
                End If
            End If
        End If
    End If
End Sub

Public Function FunFormtCasaDesc(XLF_VALOR As String, XLI_FIXO As Integer) As String
    Dim XLI_TAMANHO         As Integer
    Dim XLI_POSVIRGULA      As Integer
    Dim XLT_CASADECIMAL     As String
    Dim XLI_CASADECIMAL     As Integer
    If Len(Trim(XLF_VALOR)) > 0 Then
        If IsNumeric(XLF_VALOR) Then
            XLI_TAMANHO = Len(Trim(XLF_VALOR))
            If XLI_FIXO = 0 Then
                XLI_POSVIRGULA = InStr(XLF_VALOR, ",")
                If XLI_POSVIRGULA > 1 Then
                    XLT_CASADECIMAL = Mid(XLF_VALOR, XLI_POSVIRGULA + 1)
                    XLI_CASADECIMAL = Len(Trim(XLT_CASADECIMAL))
                    FunFormtCasaDesc = FormatNumber(XLF_VALOR, XLI_CASADECIMAL)
                Else
                    FunFormtCasaDesc = FormatNumber(XLF_VALOR, 4)
                End If
            Else
                FunFormtCasaDesc = FormatNumber(XLF_VALOR, XLI_FIXO)
            End If
        End If
    End If
End Function





Public Function FunTipoMoeda() As String
    Dim XLO_MOEDA As Object
    XGT_SQL = "SELECT * FROM Moedas WHERE moed_tx_Padrao='S'"
    SubQOpenRecordset XLO_MOEDA, XGT_SQL, Estatico
    FunTipoMoeda = XLO_MOEDA.Fields("moed_tx_Indexacao")
    XLO_MOEDA.Close
End Function

'ATAULIZA O CUSTO MÉDIO DAS OPERAÇÕES DE DOAÇÃO, DEVOLUÇÃO A CC, APL,  E AJUSTE INVENTARIOS
Public Sub SubAtualizaEntrada(XLL_CODMOVIMENTO As Long, _
                              XLL_CODITEM As Long, _
                              XLL_CUSTOMEDION As Double)

'PARAMETROS
    'XLL_CODMOVIMENTO   => CODIGO DO MOVIMENTO
    'XLL_CODITEM        => CODIGO DO ITEM A SER ALTERADO
    'XLL_CUSTOMEDION    => VALOR DO CUSTO MÉDIO NACIONAL
    'XLL_CUSTOMEDIOI    => VALOR DO CUSTO MÉDIO INDEXADO

'VARIAVEIS
    Dim XLO_ATUALIZA As ADODB.Recordset     'QUERY
    Dim XLF_VLTOTAL  As Double              'VALOR TOTAL DA ENTRADA
    Dim XLF_FATOR    As Double              'FATOR DE CORREÇÃO
    Dim XLF_QUANT    As Double              ' QUANTIDADES

'ATUALIZA VALOR DO ITEM
    'XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO & _
              " AND iten_cd_Codigo = " & XLL_CODITEM
              
    XGT_SQL = "SELECT mate_cd_Reduzido,unfo_cd_UnidadeFornecimento,iten_vl_QuantItem FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO & _
              " AND iten_cd_Codigo = " & XLL_CODITEM
              
    SubQOpenRecordset XLO_ATUALIZA, XGT_SQL, Estatico
    If Not XLO_ATUALIZA.EOF Then
        If XLO_ATUALIZA!unfo_cd_UnidadeFornecimento = funUnPadrao(XLO_ATUALIZA!mate_cd_Reduzido) Then
            XGT_SQL = "UPDATE ItensEntrada SET iten_vl_UnitarioItem=" & FunTrataFloat(XLL_CUSTOMEDION) & _
                      " WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO & " AND iten_cd_Codigo = " & XLL_CODITEM
        Else
            XLF_QUANT = FunConverteUnContrPadrao(XLO_ATUALIZA!mate_cd_Reduzido, _
                                                 XLO_ATUALIZA!unfo_cd_UnidadeFornecimento, _
                                                 XLO_ATUALIZA!iten_vl_QuantItem)
            XLF_FATOR = XLF_QUANT / XLO_ATUALIZA!iten_vl_QuantItem
            XGT_SQL = "UPDATE ItensEntrada SET iten_vl_UnitarioItem=" & FunTrataFloat(XLL_CUSTOMEDION * XLF_FATOR) & _
                      " WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO & " AND iten_cd_Codigo = " & XLL_CODITEM
        End If
        Conexao.Execute XGT_SQL
    End If
    XLO_ATUALIZA.Close
    Set XLO_ATUALIZA = Nothing
    
'=======================================================================================================================
'ATUALIZA VALOR TOTAL DA OPERAÇÃO
    'XGT_SQL = "SELECT * FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO
    
    XGT_SQL = "SELECT iten_vl_QuantItem,iten_vl_Unitarioitem FROM ItensEntrada WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO
    
    SubQOpenRecordset XLO_ATUALIZA, XGT_SQL, Estatico
    XLF_VLTOTAL = 0
    Do While Not XLO_ATUALIZA.EOF
        XLF_VLTOTAL = XLF_VLTOTAL + (CDbl(XLO_ATUALIZA!iten_vl_QuantItem) * CDbl(XLO_ATUALIZA!iten_vl_Unitarioitem))
        XLO_ATUALIZA.MoveNext
    Loop
    XGT_SQL = "UPDATE EntradaMateriais SET enma_vl_ValorMercadoria = " & FunTrataFloat(FunNuloVal(XLF_VLTOTAL)) & _
              " WHERE enma_nr_Ordem = " & XLL_CODMOVIMENTO
    Conexao.Execute XGT_SQL
    XLO_ATUALIZA.Close
    Set XLO_ATUALIZA = Nothing
    
End Sub

Public Function funAlmoxarifadoOper(XLI_USUARIO As Integer) As String
'VARIAVEIS
    Dim XLO_ALMOXARIFADO As ADODB.Recordset
    Dim XLT_ALMOXARIFADO As String
    
    'PEGA O C.C. DO USUARIO
    XGT_SQL = "SELECT * FROM Funcionarios WHERE func_cd_Operador=" & XLI_USUARIO
    SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Estatico
    If Not XLO_ALMOXARIFADO.EOF Then
        If FunNulo(XLO_ALMOXARIFADO!cere_cd_PCR) <> "" Then
            XLT_ALMOXARIFADO = XLO_ALMOXARIFADO!cere_cd_PCR
        Else
            funAlmoxarifadoOper = "0"
            XLO_ALMOXARIFADO.Close
            Exit Function
        End If
    Else
        funAlmoxarifadoOper = "0"
        XLO_ALMOXARIFADO.Close
        Exit Function
    End If
    XLO_ALMOXARIFADO.Close
    
    'VERIFICA SE CR CONTROLA ESTOQUE
    XGT_SQL = "SELECT * FROM CentroResultados WHERE cere_cd_pcr = '" & _
    XLT_ALMOXARIFADO & "'"
    SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Estatico
    If Not XLO_ALMOXARIFADO.EOF Then
        If XLO_ALMOXARIFADO!cere_bl_ContrAlmoxarifado = "S" Then
            funAlmoxarifadoOper = XLO_ALMOXARIFADO!cere_cd_estruturado
            XLO_ALMOXARIFADO.Close
            Exit Function
        Else
            funAlmoxarifadoOper = "0"
            XLO_ALMOXARIFADO.Close
            Exit Function
        End If
    Else
        funAlmoxarifadoOper = "0"
        XLO_ALMOXARIFADO.Close
        Exit Function
    End If
    
End Function

Public Function funNomeMoeda() As String
    Dim XLO_MOEDA As ADODB.Recordset
    XGT_SQL = "SELECT * FROM Moedas WHERE moed_tx_Padrao='S'"
    SubQOpenRecordset XLO_MOEDA, XGT_SQL, Estatico
    If Not XLO_MOEDA.EOF Then
        funNomeMoeda = XLO_MOEDA!moed_tx_descricao
    Else
        funNomeMoeda = ""
    End If
    XLO_MOEDA.Close
End Function
