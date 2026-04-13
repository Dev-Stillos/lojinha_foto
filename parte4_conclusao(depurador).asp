<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<!-- #include virtual="gerencial_foto/includes/sha256.asp" -->
<!-- #include virtual="gerencial_foto/includes/classe_fechamento(depurador).asp" -->
<!-- #include virtual="gerencial_foto/includes/classe_modulo_ppv.asp" -->
<%
Dim COD_VENDEDOR, COD_PEDIDO, PEDIDO_EXTRA, concluir
'Chave AVANCAR nada mais é que o controle se há produtos agregados pendentes, se houver não permite que o usuário avance.
'Inicia válido
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))
concluir = Request.QueryString("concluir")
concluir = Replace(concluir,"bvvcaqwPjhh","")
concluir = formatNumber(0&criptografar(concluir),0)

If Session("COD_VENDEDOR") = Empty Then
Session.Abandon()
Response.Redirect("index.asp")
End if

'Verifica se o pedido não está finalizado
AbrirConexao()

Dim rsPedido

	Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR, PAGAMENTO_EM_DINHEIRO, PEDIDO_EXTRA FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
		If not rsPedido.Eof then
			If rsPedido("FINALIZA_VENDEDOR") = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp")
			End If
			EM_DINHEIRO = formatNumber(0&rsPedido("PAGAMENTO_EM_DINHEIRO"))
			PEDIDO_EXTRA = rsPedido("PEDIDO_EXTRA")
		Else
			Session.Abandon()
			Response.Redirect("index.asp")
		End If
	
	rsPedido.Close()
	Set rsPedido = Nothing	

FecharConexao()

dim valor_comissao

'--------------------------------------
If concluir = 123456789787 Then
	AbrirConexao()

		dim possue_boletos, mensagem_email
		possue_boletos = false

		valor_comissao = fechamentoRetornaValorComissaoPedido(cod_pedido,1,true)
		valor_comissao = cdbl(valor_comissao)

		'BUSCAMOS O VALOR DO PEDIDO
		'VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS
		Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS WHERE COD_PEDIDO="&COD_PEDIDO)
		if not rsProdutosTotal.Eof Then
			XTOTAL_AGREGADOS = formatNumber(0&rsProdutosTotal("XTOTAL_AGREGADOS"))/1
		End If
		rsProdutosTotal.Close()
		Set rsProdutosTotal = Nothing

		'VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS
		Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS WHERE COD_PEDIDO="&COD_PEDIDO)
		if not rsProdutosTotal.Eof Then
			XTOTAL_ALBUNS = formatNumber(0&rsProdutosTotal("XTOTAL_ALBUNS"))/1
		End If
		rsProdutosTotal.Close()
		Set rsProdutosTotal = Nothing

		'VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE
		Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE WHERE COD_PEDIDO="&COD_PEDIDO)
		if not rsProdutosTotal.Eof Then
			XTOTAL_PRODUTOS_A_PARTE = formatNumber(0&rsProdutosTotal("XTOTAL_PRODUTOS_A_PARTE"))/1
		End If
		rsProdutosTotal.Close()
		Set rsProdutosTotal = Nothing

		'BUSCAMOS DESCONTOS'
		set rsProdutosTotal = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")
		if not rsProdutosTotal.Eof Then
			XTOTAL_DESCONTO = formatNumber(0&rsProdutosTotal(0))/1
		End If
		rsProdutosTotal.Close()
		Set rsProdutosTotal = Nothing

		QTD_EM_PRODUTOS = formatCurrency(XTOTAL_AGREGADOS + XTOTAL_ALBUNS + XTOTAL_PRODUTOS_A_PARTE - XTOTAL_DESCONTO)
		'FIM BUSCAMOS O VALOR DO PEDIDO

		dim valor_total_boletos,qtd_parcelas_boletos, porcentagem_boleto,valor_comissao_boleto
		valor_total_boletos = 0
		'BUSCAMOS O VALOR LANCADO EM BOLETOS
		set rs = objConexao.Execute("SELECT SUM(valor) as valor_total_boletos , COUNT(*) as qtd_parcelas FROM TB_PEDIDOS_BOLETOS WHERE cod_pedido = "&sqlNumero(cod_pedido))
		if not rs.Eof then
			valor_total_boletos = rs(0)	
			qtd_parcelas_boletos = int(""&rs(1))
		end if
		rs.Close
		set rs = nothing

		if cdbl(0&valor_total_boletos) > 0 then
			possue_boletos = true
		end if

		if possue_boletos then

			'CALCULAMOS A REPRESENTATIVIDADE DO VALOR LANÇADO EM BOLETOS SOBRE O VALOR TOTAL DO PEDIDO 
			porcentagem_boleto = (cdbl(""&valor_total_boletos)/QTD_EM_PRODUTOS)* 100
			porcentagem_boleto = cdbl(formatNumber(porcentagem_boleto,2))
			valor_comissao_boleto =  cdbl(formatNumber(valor_comissao * (porcentagem_boleto/100)))

			'INCLUIMOS A COMISSAO NOS BOLETOS DE ACORDO COM A REPRESENTATIVIDADE DO VALOR LANÇADO EM BOLETOS SOBRE O VALOR TOTAL DO PEDIDO
			dim valor_primeira_comissao, valor_parcelas_comissao
			valor_parcelas_comissao = cdbl(valor_comissao_boleto) / qtd_parcelas_boletos
			valor_parcelas_comissao = cdbl(formatNumber(valor_parcelas_comissao,2))
			valor_primeira_comissao = cdbl(valor_parcelas_comissao+(valor_comissao_boleto - (qtd_parcelas_boletos*valor_parcelas_comissao)))

			'UPDATE DOS BOLETOS
			objConexao.Execute("UPDATE TB_PEDIDOS_BOLETOS SET valor_comissao_vendedor = "&sqlNumero(valor_parcelas_comissao)&" WHERE cod_pedido = "&sqlNumero(cod_pedido))

			'UPDATE DA PRIMEIRA PARCELA'
			objConexao.Execute("UPDATE TB_PEDIDOS_BOLETOS SET valor_comissao_vendedor = "&sqlNumero(valor_primeira_comissao)&" WHERE cod_pedido = "&sqlNumero(cod_pedido)&" AND parcela = 1")

		end if

		objConexao.Execute("UPDATE TB_PEDIDOS SET FINALIZA_VENDEDOR = 1 WHERE COD_PEDIDO ="&COD_PEDIDO&" LIMIT 1")
				
		'Muda status das fichas na produção
		Set rs=objConexao.Execute("SELECT * FROM TB_PEDIDOS_FORMANDOS WHERE COD_PEDIDO = '"&COD_PEDIDO&"'")
		While not rs.Eof
			objConexao.Execute( " UPDATE TB_PRODUCAO_LOTES_FORMANDOS SET STATUS	= '2' "&_
								" WHERE COD_FORMANDO= "&rs("COD_FORMANDO")&" LIMIT 1")
		rs.MoveNext()
		Wend
		rs.Close
		Set rs=Nothing

		Response.Redirect("parte5_finalizacao.asp?possue_boletos="&possue_boletos)
	FecharConexao()
End If
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
<style type="text/css">
<!--
.style3 {
	font-size: 14px;
	font-weight: bold;
}
.style5 {font-size: 18px}
-->
</style>
</head>
<script language="javascript">
function mClk(src, url)
{    
	//if(event.srcElement.tagName=='TD')
	//	{
	//		src.children.tags('A')[0].click(); 
	//	}
	location.href = url;

}
<%If Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Dinheiro" then%>
function validaFormDinheiro(){

		d = document.addDinheiro
		if (d.EM_DINHEIRO_NOVO.value == ""){
		alert("Digite o valor em dinheiro");	
		d.EM_DINHEIRO_NOVO.focus();
		return false;
		}
<%end if%>
<%If comando = "alterar" and fp = "d" then%>
function validaFormDinheiro2(){

		d = document.alterarDinheiro
		if (d.EM_DINHEIRO_NOVO_ALTERAR.value == "" || d.EM_DINHEIRO_NOVO_ALTERAR.value == 0){
			alert("Preencha o campo valor em dinheiro!");	
			d.EM_DINHEIRO_NOVO_ALTERAR.focus();
			return false;
		}

}
<%end if%>
function confirmarFinalizacao() {
	if(YNconfirm('Tem certeza que deseja finalizar este pedido?')){
		location.href = '?cod_pedido=<%=criptografar(cod_pedido)%>&concluir=bvvcaqwPjhh<%=criptografar(123456789787)%>'
	}
}

</script>

<!--INICIO VALIDAÇÃO SIM/NÃO-->
<script language="javascript">
function YNconfirm(txt){
return typeof(suporteVBscript)=="undefined"?confirm(txt):VBconfirm(txt)==6
}
</script>
<script language="vbscript">
suporteVBscript=1
function VBconfirm(mensagem)

 VBconfirm=msgbox(mensagem,vbyesno)
end function

</script>
<!--FIM VALIDAÇÃO SIM/NÃO-->

<body>
<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
<tr>
<td width="688"><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td><img style="padding-top:20px" src="imagens/4_passo.jpg" width="688" height="80" /></td>
</tr>

<tr>
<td align="center">
<div id="tb_principal">
	  <table width="98%" border="1" align="center" 	cellpadding="2" style="border-collapse:collapse; background-color:#FDF4D5">
<tr>

    <td width="28%"><div align="center"><strong>C&oacute;d. Formando </strong></div></td>
    <td width="26%"><div align="center"><strong>&Aacute;lbum</strong></div></td>
    <td width="46%"><div align="center"><strong>Formando</strong></div></td>
  </tr>
  <%
  Dim rsFormana
  AbrirConexao()
  Set rsFormana = objConexao.Execute("SELECT TB_FICHAS_IDENTIFICACAO.ALBUM, TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
									"FROM TB_FICHAS_IDENTIFICACAO "&_
									"INNER JOIN TB_PEDIDOS_FORMANDOS ON TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
									"WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO="&COD_PEDIDO&" ORDER BY TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO")
  While not rsFormana.Eof
  %>  
  	<tr>
    <td><div align="center"><%=digito(rsFormana("COD_FORMANDO"))%></div></td>
    <td><div align="center"><%=rsFormana("ALBUM")%></div></td>
    <td><div align="left"><%=rsFormana("NOME_FORMANDO")%></div></td>
  </tr>
  <%
  rsFormana.MoveNext()
  Wend
  
  rsFormana.Close()
  Set rsFormana = Nothing
  FecharConexao()
  %>
</table>
<br />
					
                    <%If int(PEDIDO_EXTRA) = 2 Then%>
                    <p align="center" class="style5">
                    Confirma&ccedil;&atilde;o de Lan&ccedil;amento
                    </p>
<table style="border-top:#CCCCCC solid 1px; border-bottom:#666666 double 3px; padding:3px" width="100%" border="0" cellspacing="3" cellpadding="3">
                      <tr>
                        <td width="45%"><div align="right"><span class="style3">Total lan&ccedil;ado em produtos:</span></div></td>
                        <td width="27%"><div align="right" class="style3"><%
						Dim rsProdutosTotal, QTD_EM_PRODUTOS, XTOTAL_AGREGADOS, XTOTAL_ALBUNS, XTOTAL_PRODUTOS_A_PARTE, XTOTAL_DESCONTO
						AbrirConexao()
						
						QTD_EM_PRODUTOS = 0
						XTOTAL_AGREGADOS = 0
						XTOTAL_ALBUNS = 0
						XTOTAL_PRODUTOS_A_PARTE = 0
						
							'VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_AGREGADOS = formatNumber(0&rsProdutosTotal("XTOTAL_AGREGADOS"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
							'VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_ALBUNS = formatNumber(0&rsProdutosTotal("XTOTAL_ALBUNS"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
							'VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_PRODUTOS_A_PARTE = formatNumber(0&rsProdutosTotal("XTOTAL_PRODUTOS_A_PARTE"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
							'BUSCAMOS DESCONTOS'
							set rsProdutosTotal = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")
							if not rsProdutosTotal.Eof Then
								XTOTAL_DESCONTO = formatNumber(0&rsProdutosTotal(0))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing

							QTD_EM_PRODUTOS = formatCurrency(XTOTAL_AGREGADOS + XTOTAL_ALBUNS + XTOTAL_PRODUTOS_A_PARTE - XTOTAL_DESCONTO)

						%>
						<%=QTD_EM_PRODUTOS%></div></td>

                        <td width="28%">
						
					    <div align="center"><a href="parte2_inclusao_produtos_agregados.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar produtos</a></div></td>
                      </tr>
                      <tr>
                        <td><div align="right" class="style3">
                          <div align="right">Total lan&ccedil;ado em forma de pagamento:</div>
                        </div></td>
                        <td><div align="right" class="style3"><%
						Dim rsVALOR_TOTAL, VALOR_TOTAL, PAGAMENTO_EM_DINHEIRO, XTOTAL_CHEQUE, XTOTAL_CARTAO
						
						AbrirConexao()
						
							Set rsVALOR_TOTAL = objConexao.Execute("SELECT XTOTAL_BOLETO,PAGAMENTO_EM_DINHEIRO, XTOTAL_CHEQUE, XTOTAL_CARTAO FROM VW_PEDIDOS_TOTAL_RECEBIDO WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
							
								If not rsVALOR_TOTAL.Eof Then
									
									PAGAMENTO_EM_DINHEIRO = formatNumber(0&rsVALOR_TOTAL("PAGAMENTO_EM_DINHEIRO"))
									XTOTAL_CHEQUE = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CHEQUE"))
									XTOTAL_CARTAO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CARTAO"))
									XTOTAL_BOLETO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_BOLETO"))
									VALOR_TOTAL = (PAGAMENTO_EM_DINHEIRO/1 + XTOTAL_CHEQUE/1 +  XTOTAL_CARTAO/1 + XTOTAL_BOLETO/1)

								End IF
								
							rsVALOR_TOTAL.Close()
							Set rsVALOR_TOTAL = Nothing
						
						%><%=formatCurrency(VALOR_TOTAL)%></div></td>
                        
												
						<td><div align="center"><a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar Pagamentos</a></div></td>
                      </tr>
<%
						'Crédito de formando, quando há algum saldo residual por algum motivo vindo da formatura.
						
						Dim TOTAL_CREDITO
						TOTAL_CREDITO = 0
						
						sql =	" SELECT SUM(IFNULL(TB_FICHAS_IDENTIFICACAO.CREDITO_EM_VALOR,0)) AS TOTAL_CREDITO "&_
								" FROM TB_PEDIDOS_FORMANDOS INNER JOIN TB_FICHAS_IDENTIFICACAO ON "&_
								" TB_PEDIDOS_FORMANDOS.COD_FORMANDO =  "&_
								" TB_FICHAS_IDENTIFICACAO.COD_FORMANDO WHERE  "&_
								" TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO&" GROUP BY TB_PEDIDOS_FORMANDOS.COD_PEDIDO"
						
						Set rsCredito = objConexao.Execute(sql) 
										
										If not rsCredito.Eof Then
											TOTAL_CREDITO = formatNumber(0&rsCredito("TOTAL_CREDITO"))
										End If
										
						rsCredito.Close
						Set rsCredito = Nothing
					  
					  'SOMA DE QUALQUER FORMA E ALTERA O VALOR TOTAL (DEFAULT CRÉDITO = "0")
					  VALOR_TOTAL = (VALOR_TOTAL + TOTAL_CREDITO)/1
					  
					  If TOTAL_CREDITO > 0 Then %>
                    	  <tr>
                        <td><div align="right"><strong class="style3">Total em Cr&eacute;dito da Formatura:</strong></div></td>
                        <td><div align="right"><span class="style5"><%=formatCurrency(TOTAL_CREDITO)%></span></div></td>
                        <td>&nbsp;</td>
                      </tr>
                      <tr bgcolor="#E6E6E6">
                        <td><div align="right"><strong class="style3">Total em Pagamento + Cr&eacute;dito:</strong></div></td>
                        <td><div align="right"><span class="style5"><%=formatCurrency(VALOR_TOTAL)%></span></div></td>
                        <td>&nbsp;</td>
                      </tr>
					  <%
					  End If
					 
					  %>
                    </table>
                    
   					<%
					Dim valor1, valor2
					valor1 = formatNumber(VALOR_TOTAL)
					valor2 = formatNumber(QTD_EM_PRODUTOS)
					%>
                    <%If valor1 <> valor2 Then %>
        				<div class="red" style="padding:15px; background-color:#FFC; font-size:14px"><strong>Atenção para concluir a venda é necessário que o valor dos produtos seja igual ao valor pago pelos clientes.</strong></div>
                        <em>Obs.: Quando o cliente tiver crédito de formatura será somado no valor pago</em>
                    
                    <%Elseif not pedidoProdutoValorCorreto(cod_pedido,false) Then%>
                    	<div class="red" style="padding:15px; background-color:#FFC; font-size:14px"><strong>Atenção para concluir a venda é necessário que o valor dos produtos seja igual ou superior o valor dos itens no boletim informativo. Para saber os valores dos boletins informativos clique no contrato desejado: <br />
							<%
							AbrirConexao()
							
							Dim contratos
								Set rs=objConexao.Execute("SELECT COD_CONTRATO, DESCRICAO FROM VW_PEDIDOS_FORMANDOS WHERE COD_PEDIDO = "&sqlTexto(cod_pedido))
									
									While not rs.Eof
									
										Set rs2=objConexao.Execute("SELECT COD_BOLETIM_INFORMATIVO FROM TB_BOLETIM_INFORMATIVO_CONTRATOS WHERE COD_CONTRATO = "&sqlTexto(rs("cod_contrato")))
										
										If not rs2.Eof Then
											contratos = ", <a href='imprimir_bi.asp?i="&criptografar(rs2("COD_BOLETIM_INFORMATIVO"))&"' target='_blank'>"&rs("DESCRICAO")&"</a>"
										End If
										
										rs2.Close
										Set rs2=Nothing
										
									rs.MoveNext
									Wend
									
								rs.Close
								Set rs=Nothing
							
							If contratos <> "" Then
								contratos = Mid(contratos,3,Len(contratos))
								Response.Write(contratos)
							End If
							
							FecharConexao()
							%>
                            
                            </strong>
                            <br />
                            <em>Obs.: Somente contratos que possuem boletim informativo serão validados e listados acima.</em>
                            </div>
                    
                    <%Else%>
        				<br />
					  	<br />
                        <input type="button" onclick="confirmarFinalizacao()" name="btnConcluir" value="Concluir Lançamento" />
                    <%End If
                    Else%>
<p align="center" class="style5">
                    Confirma&ccedil;&atilde;o de Lan&ccedil;amento
                    de Pedido Extra</p>
					                    <table style="border-top:#CCCCCC solid 1px; border-bottom:#666666 double 3px; padding:3px" width="100%" border="0" cellspacing="3" cellpadding="3">
                      <tr>
                        <td width="45%"><div align="right"><span class="style3">Total lan&ccedil;ado em produtos:</span></div></td>
                        <td width="27%"><div align="right" class="style3">
                          <%
						AbrirConexao()
						
						QTD_EM_PRODUTOS = 0
						
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS WHERE COD_PEDIDO="&COD_PEDIDO)
							
								if not rsProdutosTotal.Eof Then
									
									XTOTAL_PRODUTOS_A_PARTE = formatNumber(0&rsProdutosTotal("XTOTAL_PRODUTOS_A_PARTE"))/1
									
									QTD_EM_PRODUTOS = formatCurrency(XTOTAL_PRODUTOS_A_PARTE)
									
								Else
									
									QTD_EM_PRODUTOS = 0
									
								End If
							
							
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							

							'BUSCAMOS DESCONTOS'
							set rsProdutosTotal = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")
							if not rsProdutosTotal.Eof Then
								XTOTAL_DESCONTO = formatNumber(0&rsProdutosTotal(0))/1
							End If
							rsProdutosTotal.Close()

						FecharConexao()
						%>
                          <%=formatCurrency(QTD_EM_PRODUTOS - XTOTAL_DESCONTO)%></div></td>

                        <td width="28%">
						
					    <div align="center"><a href="parte2_inclusao_produtos_agregados_extra.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar produtos</a></div></td>
                      </tr>
                      <tr>
                        <td><div align="right" class="style3">
                          <div align="right">Total lan&ccedil;ado em forma de pagamento:</div>
                        </div></td>
                        <td><div align="right" class="style3"><%					
						AbrirConexao()
						
							Set rsVALOR_TOTAL = objConexao.Execute("SELECT PAGAMENTO_EM_DINHEIRO, XTOTAL_CHEQUE, XTOTAL_CARTAO FROM VW_PEDIDOS_TOTAL_RECEBIDO WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
							
								If not rsVALOR_TOTAL.Eof Then
									
									PAGAMENTO_EM_DINHEIRO = formatNumber(0&rsVALOR_TOTAL("PAGAMENTO_EM_DINHEIRO"))
									XTOTAL_CHEQUE = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CHEQUE"))
									XTOTAL_CARTAO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CARTAO"))
									VALOR_TOTAL = (PAGAMENTO_EM_DINHEIRO/1 + XTOTAL_CHEQUE/1 +  XTOTAL_CARTAO/1)

								
								End IF
								
							rsVALOR_TOTAL.Close()
							Set rsVALOR_TOTAL = Nothing
						
						%><%=formatCurrency(VALOR_TOTAL)%></div></td>
                        
												
						<td><div align="center"><a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar Pagamentos</a></div></td>
                      </tr>
					  <%
					  FecharConexao()
					  %>
                    </table>
                    <br />
<br />
<br />
<input type="button" onclick="confirmarFinalizacao()" name="btnConcluir" value="Concluir Lançamento" />
                    <%End If%>
		<p><br /></p>  
        			
    
                    
					    
        </p>
		<p align="center">
</div></td>
</tr>
</table>
</body>
</html>
