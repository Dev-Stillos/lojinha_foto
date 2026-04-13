<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
function formandoDesconto(tipo_retorno, cod_formando, cod_produto, conexao_aberta)

	if not conexao_aberta then
		AbrirConexao()
	end if

	Dim rs, retorno, cod_producao_desconto, aux

	set rs = objConexao.Execute("SELECT ifnull(cod_producao_desconto,0) as cod_producao_desconto FROM TB_FICHAS_IDENTIFICACAO where cod_formando = "&sqlNumero(cod_formando) )
	if not rs.Eof then
		if int(0&rs("cod_producao_desconto")) > 0 then
			cod_producao_desconto = rs("cod_producao_desconto")
		else
			cod_producao_desconto = 0
		end if
	else
		cod_producao_desconto = 0
	end if
	rs.Close
	set rs = Nothing

	if tipo_retorno = "cod_desconto" Then '999
		 retorno = cod_producao_desconto

	elseif tipo_retorno = "produtos_desconto" then ' cod_produto1, cod_produto2...

		set rs = objConexao.Execute("SELECT * FROM TB_PRODUCAO_DESCONTOS_PRODUTOS WHERE cod_producao_desconto = "&sqlNumero(cod_producao_desconto))
		while not rs.Eof 

			aux =  aux & rs("cod_produto") & ","

		rs.movenext()
		wend
		rs.Close
		set rs = Nothing

		if aux <> "" then
			aux = mid(aux,1, len(aux)-1)
		end if

		retorno = aux

	elseif tipo_retorno = "aliquota_desconto" then ' 

		set rs = objConexao.Execute("SELECT aliquota FROM TB_PRODUCAO_DESCONTOS_PRODUTOS WHERE cod_producao_desconto = "&sqlNumero(cod_producao_desconto) &" AND cod_produto = "&sqlNumero(cod_produto))
		if not rs.Eof then
			retorno = int(0&rs(0))
		else
			retorno = 0
		end if
		rs.Close

	end if

	if not conexao_aberta then
		FecharConexao()
	end if

formandoDesconto = retorno
end function

Dim COD_VENDEDOR, COD_PEDIDO, possui_desconto
'Chave AVANCAR nada mais é que o controle se há produtos agregados pendentes, se houver não permite que o usuário avance.
'Inicia válido
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))

If Session("COD_VENDEDOR") = "" Then
	'Session.Abandon()
	'Response.Redirect("index.asp")
	'Response.Write "a"
End if


AbrirConexao()
	
'Verifica se o pedido não está finalizado
Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR, PAGAMENTO_EM_DINHEIRO, PEDIDO_EXTRA, QTD_PARCELAS FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
If not rsPedido.Eof then
	If rsPedido("FINALIZA_VENDEDOR") = 1 Then
		Session.Abandon()
		Response.Redirect("index.asp")
	else
		PEDIDO_EXTRA = rsPedido("PEDIDO_EXTRA")
	End If
Else
	Session.Abandon()
	Response.Redirect("index.asp")
End If

rsPedido.Close()
Set rsPedido = Nothing






comando = request.QueryString("comando")
if comando = "gravar_desconto" then

	dim aplicar_desconto, COD_PEDIDO_form, aplicar_desconto_foto
	aplicar_desconto_foto = request.form ("aplicar_desconto_foto")
	aplicar_desconto = Request.form("aplicar_desconto")
	COD_PEDIDO_form = request.form("COD_PEDIDO")


	if (aplicar_desconto <> "" or aplicar_desconto_foto <> "") and COD_PEDIDO_form <> "" then


		'PRIMEIRO VERIFICAMOS DESCONTO NO ALBUM
		'PARA TERMOS CERTEZA DE MARCAR SOMENTE OS FORMANDOS COM DESCONTO SELECIONADO, LIMPAMOS TODOS OS DESCONTOS DO PEDIDO
		if PEDIDO_EXTRA = 2 then
			'SOMENTE ZERAMOS SE FOR PEDIDO EXTRA PARA NÃO GERAR EM PEDIDOS ANTERIORES, 
			'JÁ QUE ESTE CONTROLE É FEITO NA TB_FORMANDOS_FICHA_IDENTIFICACAO
			objConexao.Execute("UPDATE TB_FICHAS_IDENTIFICACAO set aliquota_desconto_foto = NULL WHERE cod_formando in (SELECT cod_formando from TB_PEDIDOS_FORMANDOS where cod_pedido = "&sqlNumero(COD_PEDIDO_form)&") ")
		end if

		if aplicar_desconto_foto <> "" and PEDIDO_EXTRA = 2 then
			Set rsDesconto = objConexao.Execute("SELECT PD.COD_FOTO_PADRAO, FI.COD_FORMANDO FROM TB_FICHAS_IDENTIFICACAO FI INNER JOIN TB_PRODUCAO PD on FI.COD_PRODUCAO = PD.COD_PRODUCAO WHERE cod_formando in ("&aplicar_desconto_foto&")")
			while not rsDesconto.Eof
				aliquota = int(0&formandoDesconto("aliquota_desconto", rsDesconto("COD_FORMANDO"), rsDesconto("COD_FOTO_PADRAO"), true))

				if aliquota <> "" then
					'SE HOUVER DESCONTO ATUALIZAMOS A TB_FICHAS_IDENTIFICACAO COM A ALIQUOTA

					objConexao.execute("UPDATE TB_FICHAS_IDENTIFICACAO set aliquota_desconto_foto = "&sqlNumero(aliquota)&" WHERE cod_formando = "&sqlNumero(rsDesconto("cod_formando")))
				end if

			rsDesconto.movenext
			Wend
			rsDesconto.Close
			set rsDesconto = Nothing
		end if

		'AGORA VERIFICAMOS DESCONTOS DOS EXTRAS 
		'PARA TERMOS CERTEZA DE MARCAR SOMENTE OS PRODUTOS COM DESCONTO SELECIONADO, LIMPAMOS TODOS OS DESCONTOS DO PEDIDO
		objConexao.execute("UPDATE TB_PEDIDOS_PRODUTOS SET cod_producao_desconto = NULL, aliquota = NULL WHERE cod_pedido = "&sqlNumero(COD_PEDIDO_form))

		if aplicar_desconto <> "" then		
			set rs = objConexao.execute("SELECT * FROM TB_PEDIDOS_PRODUTOS WHERE cod_pedido = "&sqlNUmero(COD_PEDIDO_form)&" AND cod_pedido_produto in ("&aplicar_desconto&")")
			if not rs.Eof then
				while not rs.Eof
					aliquota = int(0&formandoDesconto("aliquota_desconto", rs("COD_FORMANDO"), rs("cod_produto"), true))
					cod_producao_desconto = int(0&formandoDesconto("cod_desconto", rs("cod_formando"),"" , true))

					objConexao.Execute("UPDATE TB_PEDIDOS_PRODUTOS SET cod_producao_desconto = "&sqlNumero(cod_producao_desconto)&", aliquota = "&sqlNumero(aliquota)&" WHERE cod_pedido_produto = "&sqlNumero(rs("cod_pedido_produto")))

				rs.movenext()
				Wend
			end if
			rs.Close
			set rs = Nothing
		end if
	else
		'LIMPAMOS TUDO
		if COD_PEDIDO_form <> "" then
			objConexao.Execute("UPDATE TB_FICHAS_IDENTIFICACAO set aliquota_desconto_foto = NULL WHERE cod_formando in (SELECT cod_formando from TB_PEDIDOS_FORMANDOS where cod_pedido = "&sqlNumero(COD_PEDIDO_form)&") ")

			objConexao.execute("UPDATE TB_PEDIDOS_PRODUTOS SET cod_producao_desconto = NULL, aliquota = NULL WHERE cod_pedido = "&sqlNumero(COD_PEDIDO_form))
		end if
	end if

	Response.redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO))
end if

fecharConexao()
possui_desconto =false 	
'----------------------------------------------------
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
	<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
	<script type="text/javascript" src='js/jquery-1.11.2.min.js'></script>
	<script type="text/javascript" src='js/bootstrap.min.js'></script>
	<link rel="stylesheet" type="text/css" href="css/bootstrap.min.css" />
	<link type="text/css" rel="stylesheet" href="css/principal.css"></link>
	<title>Loja Virtual - Stillo's Produções e Eventos</title>
</head>
<body>
	<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
		<tr>
			<td width="688">
				<img src="imagens/cabecalho.jpg" width="688" height="109" />
			</td>
		</tr>
		<tr>
			<td>
				<img src="imagens/3_passo.jpg" />
			</td>
		</tr>
		<tr>
			<td align="center"><div id="tb_principal">
			<!-- inicio corpo-->
			<form method="post" action="?comando=gravar_desconto&cod_pedido=<%=criptografar(cod_pedido)%>">
			<div class="alert alert-info">
				<strong>Atenção</strong>
				<br />
				Este formando possui descontos, selecione quais você deseja aplicar.
			</div>
			<%
			AbrirConexao()

			Dim produtos_desc
			sql = "SELECT FI.COD_PRODUCAO, FI.ALBUM, FI.INICIAL, FI.BRINDE, "&_
					"FI.PRODUTO_AGREGADO, FI.NOME_FORMANDO, FI.COMISSAO, PF.COD_FORMANDO, PD.COD_FOTO_PADRAO, FI.Valor_un, FI.faturado , FI.aliquota_desconto_foto "&_
					"FROM TB_FICHAS_IDENTIFICACAO FI "&_
					"INNER JOIN TB_PEDIDOS_FORMANDOS PF ON FI.COD_FORMANDO = PF.COD_FORMANDO "&_
					"INNER JOIN TB_PRODUCAO PD ON FI.COD_PRODUCAO = PD.COD_PRODUCAO "&_
					"WHERE PF.COD_PEDIDO = "&COD_PEDIDO

			
			Set rs = objConexao.Execute(sql)
			if not rs.eof then
				while not rs.Eof
					produtos_desc = formandoDesconto("produtos_desconto", rs("COD_FORMANDO"), , true)
					'Response.write(produtos_desc)
					if produtos_desc <> "" then
						possui_desconto = true
					%>
					<table width="100%" align="center" border="1" style="border-collapse:collapse;">
					<tr>
						<td colspan="6">
							<h5><%=rs("NOME_FORMANDO")%></h5>
						</td>
					</tr>
					<tr>
						<td><strong><center>Produto</center></strong></td>
						<td><strong><center>Valor (un)</center></strong></td>
						<td><strong><center>Qtd.</center></strong></td>
						<td><strong><center>Aliquota</center></strong></td>
						<td><strong><center>valor c/desc</center></strong></td>
						<td></td>
					</tr>
						
					<%

						aliquota_album = int(0&formandoDesconto("aliquota_desconto", rs("COD_FORMANDO"), rs("COD_FOTO_PADRAO"), true))

						if aliquota_album > 0 and pedido_extra = 2 then
							%>
						

						<tr>
							<td>
							<%
								set rsAlbum = objConexao.Execute("SELECT NOME_PRODUTO FROM TB_PRODUTOS WHERE cod_produto = "&sqlNumero(rs("COD_FOTO_PADRAO")))
								if not rsAlbum.Eof then
									Response.Write rsAlbum(0)
								end if
								rsAlbum.Close
								set rsAlbum = Nothing

								valor_com_desconto = int(0&rs("Valor_un")) * (1-(aliquota_album/100))
							%>
							</td>
							<td align="right">R$ <%=arrumaNumero(rs("Valor_un"),0,2)%></td>
							<td align="center"><%=rs("faturado")%></td>
							<td align="center"><%=aliquota_album%> (%)</td>
							<td align="right">R$ <%=arrumaNumero(valor_com_desconto,0,2)%></td>
							<td align="center">
							<%
							if int(0&rs("aliquota_desconto_foto")) > 0 then
								checked = "checked='checked'"
							else
								checked = ""
							end if
							%>
								<input type="checkbox" name="aplicar_desconto_foto" aliquota='<%=aliquota_album%>' val='<%=rs("Valor_un")%>' qtd='<%=rs("faturado")%>' class='calculo_desconto' value='<%=rs("COD_FORMANDO")%>' <%=checked%> />
							</td>
						</tr>
					
						<%
						end if




					set rs2 =objConexao.Execute("SELECT a.* , b.NOME_PRODUTO FROM TB_PEDIDOS_PRODUTOS a INNER JOIN TB_PRODUTOS b on a.cod_produto = b.cod_produto WHERE a.COD_PEDIDO = "&sqlNumero(COD_PEDIDO)&" AND a.COD_FORMANDO = "&sqlNumero(rs("COD_FORMANDO"))&" AND a.cod_produto in ("&produtos_desc&")")
					if not rs2.Eof then

						while not rs2.Eof 
							aliquota = int(0&formandoDesconto("aliquota_desconto", rs("COD_FORMANDO"), rs2("cod_produto"), true))

							valor_com_desconto = int(0&rs2("Valor_un")) * (1-(aliquota/100))
							%>
							<tr>
								<td><%=rs2("NOME_PRODUTO")%></td>
								<td align="right">R$ <%=arrumaNumero(rs2("Valor_un"),0,2)%></td>
								<td align="center"><%=rs2("QUANTIDADE")%></td>
								<td align="center"><%=aliquota%> (%)</td>
								<td align="right">R$ <%=arrumaNumero(valor_com_desconto,0,2)%></td>
								<td align="center">
								<% 
								if int(0&rs2("aliquota")) > 0 then
									checked = "checked='checked'"
								else
									checked = ""
								end if
								%>
									<input type="checkbox" name="aplicar_desconto" aliquota='<%=aliquota%>' val='<%=rs2("Valor_un")%>' qtd='<%=rs2("QUANTIDADE")%>' class='calculo_desconto' value='<%=rs2("cod_pedido_produto")%>' <%=checked%> />
								</td>
							</tr>
							<%
						rs2.movenext
						Wend
					else
						%>
						<!--<tr>
							<td colspan="5">
								<div class="alert alert-warning">
									Nenhum desconto cadastrado para ente formando.
								</div>
							</td>
						</tr> -->
						<%
					end if

					%></table>
					<br />
					<%
					end if
				rs.movenext
				wend

				'MEGA SELECT FAZ UNION ENTRE AS TB_FICHA_IDENTIFICACAO(DESCONTO ALBUM) e TB_PEDIDOS_PRODUTOS (DESCONTO PRODUTOS EXTRAS)
				'NOTA NA TB_FICHAS ITENTIFICACAO BUSCAMOS TODOS OS FORMANDO DO PEDIDO COM O SELECT ABAIXO:
				'SELECT COD_FORMANDO FROM TB_PEDIDOS_FORMANDOS WHERE COD_PEDIDO = "&cod_pedido&"
				'Dim PEDIDO_EXTRA_AUX
				'Set rsAux = objConexao.Execute("SELECT PEDIDO_EXTRA FROM TB_PEDIDOS WHERE cod_pedido = "&sqlNumero(cod_pedido))
				'if not rsAux.Eof Then
				''	PEDIDO_EXTRA_AUX = rsAux(0)
				'end if
				'rsAux.Close
				'set rsAux = Nothing
				set rs3 = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")


				'Response.write("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")

				if not rs3.Eof then
					Response.write "<h5>Valor total em descontos: R$ <span id='valor_total' valt='"&rs3(0)&"'>"&arrumaNumero(rs3(0),"0,00",2)&"</span></h5>"
				end if
				rs3.Close
				set rs3 = Nothing

			else
				'sResponse.redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO))
			end if
			rs.Close
			set rs = Nothing

			fecharConexao()

			if not possui_desconto then
				'se não tiver desconto continua
				Response.redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO))
			end if


			%>
			<table width="99%">
				<tr>
					<td align="center">
						<button style="font-size:14px;">Gravar e continuar</button>	
					</td>
				</tr>
				<tr>
					<td>
						&nbsp;
					</td>
				</tr>
			</table>

			<input type="hidden" name="cod_pedido" value="<%=COD_PEDIDO%>">
			</form>
			<!-- fim corpo-->
			</div></td>
		</tr>
	</table>
</body>
</html>
<script type="text/javascript">
	$(function(){
		$(".calculo_desconto").click(function()
		{
			var aliquota = parseInt($(this).attr("aliquota"));
			var valor = parseInt($(this).attr("val"));
			var qtd = parseInt($(this).attr("qtd"));
			var valt = parseFloat($("#valor_total").attr("valt"));

			sub = (valor - valor*(1-(aliquota/100)));
			sub = sub.toFixed(2) * qtd;

			if($(this).prop('checked'))
				valt = valt + sub;
			else
				valt = valt - sub;

			$("#valor_total").attr("valt",valt);
			$("#valor_total").html(formantaNumero(valt));
		});
	});

	function formantaNumero(num)
	{
		var aux = String(num.toFixed(2));

		if(aux.indexOf(".") > 0)
			return aux.replace(".",",");
		else
			return aux+ ",00";
	}

</script>