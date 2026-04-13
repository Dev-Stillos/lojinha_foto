<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
Dim t, p(5), i

t = request.queryString("t")
for i = 0 to 5
	p(i) = request.queryString("p"&i)
next

if t = "0" then
	
	abrirconexao()
		
		set rs = objConexao.Execute("SELECT nome_arquivo, extencao FROM TB_PEDIDOS_PRODUTOS_ARQUIVOS WHERE id = "&sqlNumero(p(0)) & " and cod_usuario = "&session("cod_vendedor"))
		if not rs.Eof then
			donwloadStream(caminho_dados  &"pedidos_produtos_anexos\"& rs("nome_arquivo") &"."& rs("extencao"))
		else
			response.write "Arquivo nãso encontrado."
		end if
		rs.Close
		set rs = nothing
	
	fecharConexao()
end if
%>