<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
if session("COD_VENDEDOR") = "" Then
	Response.redirect("index.asp")
end if

dim p(10), tipo
tipo = request.form("tp")
for i = 1 to 10 
	p(i) = request.form("p"&i)
next


if (tipo = "valida_vencimento") then
	'vencimentoValido(dia, mes, ano)
	retorno = vencimentoValido(p(1), p(2), p(3))
end if


Response.write retorno

'----------------------------------------------------

function vencimentoValido(dia, mes, ano)

	dim data_vencimento
	data_vencimento = CDate(ano&"-"&mes&"-"&dia)

 	dim diferenca 
 	diferenca = datediff("d", now(), data_vencimento)

 	if diferenca > 0 Then
 		vencimentoValido = true
 	else
 		vencimentoValido = false
 	end if

end function




function buscaFormando(cod_pedido, nome_formando)

Dim retorno, rs


set rs = objConexao.Execute("select * from tb_pedidos_formandos inner join tb_fichas_identificacao on tb_fichas_identificacao.cod_formando = tb_pedidos_formandos.cod_formando")
if not rs.Eof then

end if 
rs.close
set rs = nothing


buscaFormando = retorno
end function

%>