---------------------------------------------------------------------------------------------------
--	Procedure-sp_upd_PrecoMedio.sql
--
--	DATA:		22/08/2023
--	VERSÃO:		1.01
--	AUTOR: 		Paulo Sérgio Garcia
--	DESCRIÇÃO:	Script para correção dos valores unitários dos itens de saída de
-- 				materiais (recalculo do preço médio e saldo dos materiais)
--
--	EXEMPLOS: 	EXEC sp_upd_PrecoMedio  104, '1705', 21044, '01/01/2022'
--				EXEC sp_upd_PrecoMedio  104, '1705'
--				EXEC sp_upd_PrecoMedio
--						 @empresa    	=  104,
--						 @almoxarifado	= '1705',
--						 @dataInicio 	= '01/01/2022'
---------------------------------------------------------------------------------------------------
USE [admfin_qualidados]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER PROCEDURE dbo.sp_upd_PrecoMedio        
(        
	@empresa 		INT,
	@almoxarifado	VARCHAR(8),
	@material 		INT 		= NULL,
	@dataInicio		DATETIME	= NULL
)
AS
BEGIN

	SET NOCOUNT ON; 

	--
	-- Valida parâmetros de chamada da stored procedure, gerando mensagem de erro
	-----------------------------------------------------------------------------------------------
	IF  (
			@empresa   = '' 	OR
			@empresa   IS NULL	OR
			@almoxarifado = ''  OR
			@almoxarifado IS NULL
		)
	BEGIN
		RAISERROR('Parâmetro(s) inválido(s) ou inexistente(s), favor revisar.',1,1)
		RETURN 1
	END

	--
	-- Declaração de variáveis de uso geral
	-----------------------------------------------------------------------------------------------
	DECLARE  @precoMedio			  FLOAT = 0.0
			,@saldoVlr				  FLOAT = 0.0
			,@saldoQtd				  FLOAT = 0.0
			,@materialAnterior        INT	= 0

	--
	-- Declaração de variáveis para fetch do cursor
	-----------------------------------------------------------------------------------------------
	DECLARE	 @Tipo					  VARCHAR(1)
			,@QtdFinal                FLOAT
			,@CodTipoMovimento        VARCHAR(11)
			,@Data                    DATETIME
			,@UnidadePadrao           VARCHAR(2)
			,@NatOperacao             VARCHAR(1)
			,@NatItem                 VARCHAR(1)
			,@nofi_cd_notafiscal      INT
			,@enma_nr_Serie           VARCHAR(3)
			,@enma_nr_Requisicao      VARCHAR(10)
			,@Fornecedor              VARCHAR(20)
			,@DescPCROrigem           VARCHAR(50)
			,@CodPCROrigem            VARCHAR(8)
			,@CodPCRDestino           VARCHAR(8)
			,@DescPCRDestino          VARCHAR(50)
			,@ValorUnitario           FLOAT
			,@NotasFiscais            VARCHAR(14)
			,@mate_cd_Reduzido        INT
			,@CodReduzido             INT
			,@cate_cd_Estruturado     VARCHAR(20)
			,@CodEstruturado          VARCHAR(61)
			,@mate_tx_NomeBase        VARCHAR(50)
			,@mate_tx_NomeGenerico    VARCHAR(50)
			,@empr_cd_Empresa         INT
			,@cota_vl_Valor           INT
			,@moed_cd_CodMoeda        INT
			,@mate_nr_digito          SMALLINT
			,@mate_cd_Estoque         VARCHAR

	--
	-- Declaração de cursor para inserção de tabela temporária
	-----------------------------------------------------------------------------------------------
	DECLARE db_cursor CURSOR FOR	
		SELECT * 
		  FROM ConsESTRelBalancoGeralSM 
		 WHERE empr_cd_empresa = @empresa
		   AND (CASE
					WHEN @dataInicio IS NULL 		  THEN 1
					WHEN Data >= @dataInicio 		  THEN 1
					ELSE 0
				END) = 1
		   AND (CASE
					WHEN @material IS NULL            THEN 1
					WHEN mate_cd_reduzido = @material THEN 1
					ELSE 0
				END) = 1
		   AND ((Tipo = 'S' AND CodPcrOrigem= @almoxarifado) 
		    OR (Tipo = 'E' AND CodPcrDestino= @almoxarifado))
		   AND (NatItem ='N' OR NatItem ='D' OR NatItem ='C') 
		 ORDER BY mate_cd_Reduzido, Data, tipo

	--
	-- Criação de tabela temporária para validação do processo
	-----------------------------------------------------------------------------------------------
	CREATE TABLE #Tmp_PrecoMedio
	(
		 CodItemReduzido        INT
		,Data                   DATETIME
		,Tipo					VARCHAR(1)
		,CodTipoMovimento       VARCHAR(11)
		,QtdOriginal            FLOAT
		,VlrOriginal           	FLOAT
		,SaldoQtd             	FLOAT
		,SaldoVlr           	FLOAT
		,PrecoMedio				FLOAT
		,NomeBase        		VARCHAR(50)
	)

	--
	-- Abertura do Cursor para processamento
	-----------------------------------------------------------------------------------------------
	OPEN db_cursor

	FETCH NEXT FROM db_cursor INTO		-- Lê o 1º registro do cursor
		 @Tipo
		,@QtdFinal            
		,@CodTipoMovimento    
		,@Data                
		,@UnidadePadrao       
		,@NatOperacao         
		,@NatItem             
		,@nofi_cd_notafiscal  
		,@enma_nr_Serie       
		,@enma_nr_Requisicao  
		,@Fornecedor          
		,@DescPCROrigem       
		,@CodPCROrigem        
		,@CodPCRDestino       
		,@DescPCRDestino      
		,@ValorUnitario       
		,@NotasFiscais        
		,@mate_cd_Reduzido    
		,@CodReduzido         
		,@cate_cd_Estruturado 
		,@CodEstruturado      
		,@mate_tx_NomeBase    
		,@mate_tx_NomeGenerico
		,@empr_cd_Empresa     
		,@cota_vl_Valor       
		,@moed_cd_CodMoeda    
		,@mate_nr_digito      
		,@mate_cd_Estoque     

	WHILE @@FETCH_STATUS = 0  
	BEGIN  
		
		--
		-- Inicializa valor, quantidade e preço médio na quebra de material 
		-------------------------------------------------------------------------------------------
		IF (@materialAnterior <> @mate_cd_Reduzido)
			BEGIN
				SET @materialAnterior = @mate_cd_Reduzido
				SET @saldoQtd   = 0.0
				SET @saldoVlr   = 0.0
				SET @precoMedio	= 0.0
			END

		--
		-- Calcula valor, quantidade e preço médio do item
		-------------------------------------------------------------------------------------------
		IF (@Tipo = 'E')	-- @Tipo = 'E' - Entrada de Materiais
			BEGIN
				SET @saldoQtd   = @saldoQtd + @QtdFinal
				SET @saldoVlr   = @saldoVlr + (@QtdFinal * @ValorUnitario)
				SET @precoMedio	= ROUND((@saldoVlr / @saldoQtd), 2) -- arredonda na 2ª casa decimal
			END
		ELSE 				-- @Tipo = 'S' - Saída de Materiais
			BEGIN
				SET @saldoQtd = @saldoQtd - @QtdFinal
				SET @saldoVlr = @saldoVlr - (@QtdFinal * @precoMedio)				
			END

		--
		-- Insere registros na tabela de validação
		-------------------------------------------------------------------------------------------
		INSERT INTO #Tmp_PrecoMedio (
			 CodItemReduzido 
			,Data            
			,Tipo			
			,CodTipoMovimento
			,QtdOriginal     
			,VlrOriginal     
			,SaldoQtd        
			,SaldoVlr
			,PrecoMedio
			,NomeBase
		) VALUES (
			 @mate_cd_Reduzido
			,@Data 
			,@Tipo
			,@CodTipoMovimento  
			,@QtdFinal 
			,@ValorUnitario 
			,@saldoQtd
			,@saldoVlr
			,@precoMedio
			,@mate_tx_NomeBase 			
		)

		--
		-- Atualiza os itens de saída, se saldo > 0
		-------------------------------------------------------------------------------------------
		IF (@saldoQtd <= 0.0 OR @saldoVlr <= 0.0)
			BEGIN
				SET @saldoQtd   = 0.0
				SET @saldoVlr   = 0.0
				SET @precoMedio	= 0.0
			END
		ELSE				-- Só processa se valor e qtde do saldo > 0.0
			BEGIN
				--
				-- Só processa as Saídas c/preço médio diferente do calculado
				-----------------------------------------------------------------------------------
				IF (@Tipo = 'S' AND @precoMedio <> ROUND(@ValorUnitario, 2))
					BEGIN

						UPDATE ItensSaida
						   SET itsa_vl_Unitario		  = @precoMedio,
							   itsa_vl_CustoIndexador = @precoMedio
						 WHERE mate_cd_Reduzido       = @mate_cd_Reduzido 
						   AND sama_nr_Ordem          = CAST(SUBSTRING(@CodTipoMovimento,2, 10) as int)

					END			
			END

		FETCH NEXT FROM db_cursor INTO		-- Lê o próximo registro do cursor
			 @Tipo
			,@QtdFinal            
			,@CodTipoMovimento    
			,@Data                
			,@UnidadePadrao       
			,@NatOperacao         
			,@NatItem             
			,@nofi_cd_notafiscal  
			,@enma_nr_Serie       
			,@enma_nr_Requisicao  
			,@Fornecedor          
			,@DescPCROrigem       
			,@CodPCROrigem        
			,@CodPCRDestino       
			,@DescPCRDestino      
			,@ValorUnitario       
			,@NotasFiscais        
			,@mate_cd_Reduzido    
			,@CodReduzido         
			,@cate_cd_Estruturado 
			,@CodEstruturado      
			,@mate_tx_NomeBase    
			,@mate_tx_NomeGenerico
			,@empr_cd_Empresa     
			,@cota_vl_Valor       
			,@moed_cd_CodMoeda    
			,@mate_nr_digito      
			,@mate_cd_Estoque     

	END

	CLOSE db_cursor
	
	DEALLOCATE db_cursor
	
	--
	-- Imprime Tabela temporária
	-----------------------------------------------------------------------------------------------
	SELECT * FROM #Tmp_PrecoMedio
	 ORDER BY CodItemReduzido, Data, Tipo			

	DROP TABLE #Tmp_PrecoMedio

END 
GO
