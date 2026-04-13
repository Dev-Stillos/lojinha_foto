<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
Dim COD_VENDEDOR, NOME_VENDEDOR
COD_VENDEDOR = Session("COD_VENDEDOR")


If Session("COD_VENDEDOR") = Empty Then
Session.Abandon()
Response.Redirect("index.asp")
End if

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
</script>
<body>
<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
<tr>
<td width="688"><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<!-- #include virtual="loja/includes/menu.asp" -->
<tr>
<td style="font-size:16px; color:#CC0000; padding:15px"><strong>Listagem de Produ&ccedil;&otilde;es que est&atilde;o sob a sua respons&aacute;bilidade<br />
Consultor: <%=NOME_VENDEDOR%>

</strong></td>
</tr>

<tr>
<td align="center">
<%
If Request.QueryString("msg") <> Empty Then
%>
<div style="padding:15px; border:dotted #CCCCCC 1px; background-color:#FFFFCC"><strong>
<%=Request.QueryString("msg")%></strong></div>
<br />
<%End If%>
<span class="style3">Listagem de Produ&ccedil;&otilde;es com Lotes</span>
<br /> 
 <%
			Dim rs, sql, rs2, sql2
			Dim sub_atrasados,sub_total,sub_prazo,total_atrasados,total_geral,total_prazo
			Dim DESCRICAO
			
		  	AbrirConexao()		  
 
			sql = "SELECT VW_TB_PRODUCAO_LOTES_FORMANDOS.COD_PRODUCAO, TB_PRODUCAO.DESCRICAO FROM VW_TB_PRODUCAO_LOTES_FORMANDOS LEFT JOIN TB_PRODUCAO ON VW_TB_PRODUCAO_LOTES_FORMANDOS.COD_PRODUCAO = TB_PRODUCAO.COD_PRODUCAO WHERE VW_TB_PRODUCAO_LOTES_FORMANDOS.STATUS =3 AND VW_TB_PRODUCAO_LOTES_FORMANDOS.COD_VENDEDOR ="&COD_VENDEDOR&" GROUP BY VW_TB_PRODUCAO_LOTES_FORMANDOS.COD_PRODUCAO ORDER BY TB_PRODUCAO.COD_PRODUCAO DESC"
				
			Set rs = objConexao.Execute(sql)	
				
				If not rs.Eof Then
				
					
				%>	
					<table width="98%" 
		      border="1" align="center"
					cellpadding="5" bgcolor="#FFFFFF" 
					style="border-collapse:collapse">
  <tr bgcolor="#DEEBFE">   
    <td width="62%"><div align="center"><strong>Produção</strong></div></td>
		      <td width="13%"><div align="center"><strong>Em atraso</strong></div></td>
		      <td width="13%"><div align="center"><strong>No prazo</strong></div></td>
		      <td width="12%"><div align="center"><strong>Total</strong></div></td>
		      </tr>
	
	<%
			
			While not rs.Eof
			
				'//////////		
				sub_atrasados = 0
				sub_total = 0
				sub_prazo = 0
						
					
				DESCRICAO = Ucase(rs("DESCRICAO"))
				
				Set rs2 = objConexao.Execute("SELECT SUM(IF(DATEDIFF(DATA_PRAZO,NOW()) < 0,1,0)) as ATRASADOS, COUNT(*) as TOTAL  FROM VW_TB_PRODUCAO_LOTES_FORMANDOS WHERE COD_PRODUCAO = "&rs("COD_PRODUCAO")&" AND STATUS = 3 AND COD_VENDEDOR = "&COD_VENDEDOR)
						
						If Not rs2.Eof Then
						
							
							sub_atrasados = formatNumber(0&rs2("ATRASADOS"),0)
							sub_total = formatNumber(0&rs2("TOTAL"),0)
							sub_prazo = (sub_total-sub_atrasados)/1
							
							total_atrasados =	(total_atrasados + sub_atrasados)/1
							total_geral =		(total_geral + sub_total)/1
							total_prazo =		(total_prazo + sub_prazo)/1
							
						End If
				
				rs2.Close
				Set rs2 = Nothing			
	%>		
<tr 
				<%
				Dim corr
				
				if corr = "#EAEAEA" then
				corr = "#FFFFFF"
				else
				corr = "#EAEAEA"
				end if
				%>
				bgcolor="<%=corr%>">
		          <td><div align="left">
<a href="producoes_listagem_formandos.asp?COD_PRODUCAO=<%=rs("COD_PRODUCAO")%>&DESCRICAO=<%=Ucase(DESCRICAO)%>"><%=rs("COD_PRODUCAO")%> - <%=Ucase(DESCRICAO)%></a>
				  </div></td>
                  <td><div align="center" style="height:15px; background-color:#FA9A9A; padding-top:2px"><%=sub_atrasados%></div></td>
                  <td><div align="center" style="height:15px; background-color:#00FF66; padding-top:2px"><%=sub_prazo%></div>				  </td>
			      <td><div align="center"><strong><%=sub_total%></strong></div></td>
				  </tr>
  
  <%
  rs.MoveNext()
  Wend
  
  %>
  <tr >
		          <td> </td>
		          <td><div align="center"><%=total_atrasados%></div></td>
                  <td><div align="center"><%=total_prazo%></div>				  </td>
			      <td><div align="center"><strong><%=total_geral%></strong></div></td>
				  </tr>
  </table>

		            <div align="center"><em> Obs.: Clique na produção desejada para informar o motivo prévio. </em></div>
		<%
		  Else%>
		  <br /><br /><br /><br />
        <div align="center">  <em><strong>Não há fichas pendentes para este vendedor!</strong></em></div>
		  <br /><br /><br /><br />
          <%
		  End If
		    
		  
		  
		  	rs.Close
			Set rs=Nothing
		  FecharConexao()
		  
		  %> 
                      <br />
                      <br />
                      <br />
		              <br />
          </div>

</td>
</tr>
</table>
</body>
</html>
