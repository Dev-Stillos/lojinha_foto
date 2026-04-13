<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%

Dim mensagensPagina(5,1), msg

mensagensPagina(0,0) =  "success"
mensagensPagina(0,1) =  "Arquivo enviado com sucesso, feche a janela para continuar."

mensagensPagina(1,0) =  "info"
mensagensPagina(1,1) =  "Anexe a(s) foto(s) selecionada(s) pelo formando:"

mensagensPagina(2,0) =  "danger"
mensagensPagina(2,1) =  "Arquivo inválido foi encontrado, envie o arquivo em um dos formatos abaixo:<br /><ul><li>.jpg</li><li>.jpeg</li><li>.png</li></ul>"

mensagensPagina(3,0) =  "danger"
mensagensPagina(3,1) =  "Um erro inesperado ocorreu tente novamente mais tarde."


Dim endereco, bairro, cep, cidade, estado, fone_res,  fone_cel, gravou

estados = "AC|AL|AP|AM|BA|CE|DF|ES|GO|MA|MT|MS|MG|PA|PB|PR|PE|PI|RJ|RN|RS|RO|RR|SC|SP|SE|TO"

AbrirConexao()

cod_endereco_entrega = request.querystring("ce")
if cod_endereco_entrega <> "" then

	Set rs = objconexao.execute("SELECT * FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO_ENTREGA WHERE cod_endereco_entrega = "&cod_endereco_entrega)
	if not rs.Eof then



		COD_FORMANDO= rs("COD_FORMANDO")
		endereco 	= rs("endereco")
		bairro		= rs("bairro")
		cep 		= rs("cep")
		cidade 		= rs("cidade")
		estado 		= rs("estado")
		fone_res 	= rs("fone_res")
		fone_cel	= rs("fone_cel")
		obs			= rs("obs")

	end if
	rs.close
	set rs = nothing

end if


if Request.Form("campo1") <> "" then

	COD_FORMANDO= Request.form("COD_FORMANDO")
	endereco 	= Request.form("endereco")
	bairro		= Request.form("bairro")
	cep 		= Request.form("cep")
	cidade 		= Request.form("cidade")
	estado 		= Request.form("estado")
	fone_res 	= Request.form("fone_res")
	fone_cel	= Request.form("fone_cel")
	obs			= Request.form("obs")

	if COD_FORMANDO <> "" and endereco <> "" and bairro <> "" and cep <> "" and cidade <> "" and estado <> "" then

		AbrirConexao()

			objconexao.execute("DELETE FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO_ENTREGA WHERE COD_FORMANDO = "&sqlNumero(COD_FORMANDO))			

			objconexao.execute("INSERT INTO TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO_ENTREGA (COD_FORMANDO, endereco, bairro, cep, cidade, estado, fone_cel, fone_res, obs) VALUES ("&sqlNumero(COD_FORMANDO)&", "&sqlTexto(endereco)&", "&sqlTexto(bairro)&", "&sqlTexto(cep)&", "&sqlTexto(cidade)&", "&sqlTexto(estado)&", "&sqlTexto(fone_cel)&", "&sqlTexto(fone_res)&", "&sqlTexto(obs)&")")

		fecharConexao()


gravou =  true	
	end if

else
	gravou = false
	cod_pedido = request.querystring("c")

end if

%>
<html>
	<head>
		<meta name="viewport" content="width=device-width, initial-scale=1">
		<link rel="stylesheet" type="text/css" href="css/bootstrap.min.css">
		<script type="text/javascript" src='js/jquery-1.11.2.min.js'></script>
		<script type="text/javascript" src="js/bootstrap.min.js"></script>
		<style type="text/css">
			.input100{width: 100%;}
		</style>
	</head>
	<body style="font-size:13px;">
		<div class="container">
		<%
			if gravou then 
			%>
				<div class="alert alert-success">
					Endereço gravado com sucesso! Feche a janela para continuar.
				</div>
			<%
			else
		%>

			<form action="#" method="post">
				<table width="80%" align="center" cellpadding="4px" >
					<tr>
						<td align="left"><strong>Formando:</strong></td>
						<td align="left">
							<%
								AbrirConexao()
							

								if COD_FORMANDO = "" then

									sql = "SELECT TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_PEDIDOS_FORMANDOS.COD_FORMANDO FROM TB_FICHAS_IDENTIFICACAO INNER JOIN TB_PEDIDOS_FORMANDOS ON TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO

									set rs = objconexao.execute(sql)
									if not rs.Eof then
									%>
									<select name="cod_formando" class="input100">
									<% while not rs.Eof  %>
										<option value="<%=rs("COD_FORMANDO")%>"><%=rs("NOME_FORMANDO")%></option>
									<%
										rs.movenext
										Wend
									%>
									</select>
									<%
									end if
									rs.close
									set rs = nothing

								else
									sql = "SELECT TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_PEDIDOS_FORMANDOS.COD_FORMANDO FROM TB_FICHAS_IDENTIFICACAO INNER JOIN TB_PEDIDOS_FORMANDOS ON TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO&" AND TB_PEDIDOS_FORMANDOS.cod_formando = "&sqlNumero(COD_FORMANDO)

										set rs = objconexao.execute(sql)
									if not rs.Eof then
										NOME_FORMANDO = rs("NOME_FORMANDO")
									end if
									rs.close
									set rs = nothing

									%>
										<input type="hidden" name="cod_formando" value="<%=COD_FORMANDO%>">
										<%=NOME_FORMANDO%>
									<%
								end if
								fecharConexao()
							%>
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Endereço:</strong></td>
						<td>
							<input type="text" maxlength="255" name="endereco" class="input100" value="<%=endereco%>">
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Bairro:</strong></td>
						<td>
							<input type="text" maxlength="255" name="bairro" class="input100" value="<%=bairro%>">
						</td>
					</tr>
					<tr>
						<td align="left"><strong>CEP:</strong></td>
						<td>
							<input type="text" maxlength="9" name="cep" class="input100" value="<%=cep%>">
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Cidade:</strong></td>
						<td>
							<input type="text" maxlength="50" name="cidade" class="input100" value="<%=cidade%>">
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Estado:</strong></td>
						<td>
							<select name="estado" class="input100" value="<%=endereco%>">
							<%
							estados = split(estados,"|")
							for each x in estados
								if x = estado then
									selected = "selected='selected'"
								else
									selected = ""
								end if
							%>
								<option value="<%=x%>" <%=selected%>><%=x%></option>
							<%
							next
							%>
							</select>
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Fone Residencial:</strong></td>
						<td>
							<input type="text" maxlength="50" name="fone_res" class="input100" value="<%=fone_res%>">
						</td>
					</tr>
					<tr>
						<td align="left"><strong>Fone Celular:</strong></td>
						<td>
							<input type="text" maxlength="50" name="fone_cel" class="input100" value="<%=fone_cel%>">
						</td>
					</tr>
					<tr>
						<td colspan="2" align="center"> 
							<input name=" GAVAR " value=" GRAVAR " type="submit" />
						</td>
					</tr>
				</table>
				<input type="hidden" value="1" name="campo1">
			</form>
			<%end if%>
		</div>
	</body>
</html>