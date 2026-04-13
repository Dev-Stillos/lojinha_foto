<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
If Session("COD_VENDEDOR") = Empty Then
Session.Abandon()
Response.Redirect("index.asp")
End if

Dim COD_VENDEDOR, NOME_VENDEDOR
Dim COD_PRODUCAO, DESCRICAO
Dim V_SQL
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PRODUCAO = Request.QueryString("COD_PRODUCAO")
DESCRICAO = Request.QueryString("DESCRICAO")


'Encontra nome do vendedor
AbrirConexao()

	Set rs = objConexao.Execute("SELECT NOME_VENDEDOR FROM TB_VENDEDORES where COD_VENDEDOR = "&COD_VENDEDOR)
	
		If not rs.Eof then
			NOME_VENDEDOR = rs(0)	
		End If
	
	rs.Close()
	Set rs = Nothing	

FecharConexao()
'--------------------------------------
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
	font-size: 13px;
	font-weight: bold;
}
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

function limparSelecao(cod_formando){
		var d=document.producoes;
		
		d["MOTIVO_RENOVAR_DEVOLVER_"+cod_formando].value = "";
		d["RENOVAR_DEVOLVER_"+cod_formando][0].checked = false;
		d["RENOVAR_DEVOLVER_"+cod_formando][1].checked = false;
	}	
</script>
<body>
<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
<tr>
<td width="688"><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td style="font-size:16px; color:#CC0000; padding:15px"><strong>Listagem de Formandos que est&atilde;o sob a sua respons&aacute;bilidade da produ&ccedil;&atilde;o escolhida.<br />
Consultor: <%=NOME_VENDEDOR%>

</strong></td>
</tr>

<tr>
<td align="center"><span class="style3">Listagem de Formandos da Produ&ccedil;&atilde;o: <strong><%=DESCRICAO%></strong></span>
<br /> 
      <form name="producoes" method="post" action="producoes_listagem_formandos.asp?COD_PRODUCAO=<%=COD_PRODUCAO%>&DESCRICAO=<%=DESCRICAO%>">
					
				  <table width="98%" 
		      border="1" align="center"
					cellpadding="5" bgcolor="#FFFFFF" 
					style="border-collapse:collapse">
  <tr bgcolor="#DEEBFE">   
    <td width="11%"><div align="center"><strong>Cód Formando</strong></div></td>
		      <td><div align="center"><strong>Nome</strong></div></td>
		      <td width="6%"><div align="center" class="style6">
		        <div align="center" class="style6"><strong> Saída</strong></div>
		      </div></td>
		      <td width="6%"><div align="center" class="style6"><strong>  Prazo</strong></div></td>
		      <td width="10%"><div align="center" class="style6"><strong>Qtd. dias Excedentes</strong></div></td>
		      <td width="26%"><div align="center"><strong>Motivo Pr&eacute;vio</strong></div></td>
	          <td width="6%"><div align="center"></div></td>
  </tr>
	
	<%
	AbrirConexao()

	Dim dias_excedentes, qtd_formandos, vendidos, nao_vendidos, qtd_atrasados
	
	qtd_formandos = 0
	vendidos = 0
	nao_vendidos = 0
	qtd_atrasados = 0
	
	Set rs=objConexao.Execute("SELECT * FROM VW_TB_PRODUCAO_LOTES_FORMANDOS WHERE COD_VENDEDOR = "&COD_VENDEDOR&" and COD_PRODUCAO = "&COD_PRODUCAO&" and STATUS = 3 ORDER BY NOME_FORMANDO",qtd_formandos)
	
	While not rs.Eof 
	
		'///////////////////////////////
		
		If Request.Form("MOTIVO_RENOVAR_DEVOLVER_"&rs("COD_FORMANDO")) <> Empty Then

        '    Response.Write(Request.Form("MOTIVO_RENOVAR_DEVOLVER_"&rs("COD_FORMANDO")))
		
			'1) Exclui motivo previo se existir
			V_SQL = "DELETE FROM TB_PRODUCAO_LOTES_FORMANDOS_MOTIVO_TEMPORARIA WHERE COD_FORMANDO = "&rs("COD_FORMANDO")&" AND COD_VENDEDOR = "&COD_VENDEDOR			
		'	Response.Write(V_SQL)
			objConexao.Execute(V_SQL)
		
			'2) Incluir motivo temporário
			V_SQL = "INSERT INTO TB_PRODUCAO_LOTES_FORMANDOS_MOTIVO_TEMPORARIA (COD_FORMANDO, COD_VENDEDOR, MOTIVO) VALUES ('"&rs("COD_FORMANDO")&"','"&COD_VENDEDOR&"',"&sqlTexto(Request.Form("MOTIVO_RENOVAR_DEVOLVER_"&rs("COD_FORMANDO")))&")"
		'	Response.Write(V_SQL)
			objConexao.Execute(V_SQL)
		
		End If
		
	
	%>		

  <tr>
    <td id="borderBaixo"><div align="center"><%=digito(rs("COD_FORMANDO"))%></div></td>
    <td id="borderBaixo"><div align="left"><%=rs("NOME_FORMANDO")%></div></td>
    <td id="borderBaixo"><div align="center"><%=ArrumaData(rs("DATA_SAIDA"))%></div></td>
    <td id="borderBaixo"><div align="center"><%=ArrumaData(rs("DATA_PRAZO"))%></div></td>
   <td id="borderBaixo"><div align="center"><%
   dias_excedentes = DateDiff("d",rs("DATA_PRAZO"),date())
   If int(dias_excedentes) > 0 Then
   	qtd_atrasados = qtd_atrasados + 1
   %>
   	<span style="color:#FF0000"><%=dias_excedentes%></span>
    <%
   Else
   	Response.Write("-")
   End if
   %></div></td>
   <td id="borderBaixo">
     <textarea style="width:198px" name="MOTIVO_RENOVAR_DEVOLVER_<%=rs("COD_FORMANDO")%>" cols="30" rows="3"><%=MOTIVO%></textarea>     </td>
   <td id="borderBaixo">
  
   <div align="center">
   <%If int(rs("STATUS")) = 3 Then%>
   <a id="link_<%=rs("COD_FORMANDO")%>" href="javascript:limparSelecao('<%=rs("COD_FORMANDO")%>')">Limpar</a>
   <%End If%>
   </div></td>
  </tr>
  <%
  rs.MoveNext()
  Wend
  
  %>
  </table>

        <div align="center">
		<%
		  
		    
		  
		  
		  	rs.Close
			Set rs=Nothing
		  FecharConexao()
		  
		  
		  Response.Redirect("producoes_listagem.asp?msg=Produção "&DESCRICAO&" teve os motivos prévios inseridos com sucesso.")
		  
		  %> 
                      <br />
          <input type="submit" name="Submit" value="  AVANÇAR  " />
		              <br /><br />
		              <br />
        </div>
        </form>

</td>
</tr>
</table>
</body>
</html>
