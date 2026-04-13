<%

function validaProducao (param_cod_producao, conexao_aberta) 

if not conexao_aberta then
  abriConexao()
end if 

validaProducao = false
dim cod_producao : cod_producao = int(param_cod_producao)
dim query : query = "SELECT COD_PRODUCAO FROM TB_PRODUCAO WHERE COD_PRODUCAO = " & cod_producao & " AND PRODUCAO_PUBLICA = 1 "

dim rs : set rs = objConexao.execute(query)
if not rs.Eof then
  validaProducao = true
end if
rs.close()
set rs = nothing

validaProducao = true 

if not conexao_aberta then
  fecharConexao()
end if 

end function

%>