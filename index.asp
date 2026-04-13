<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
if Request.ServerVariables("HTTPS") = "on" then

Response.Redirect("http://stillos.net/loja")

end if

Dim msg
If Request.Form("BOT")="ENTRAR" Then
	AbrirConexao()
	Dim US, SE, sql, rs
	US = Request.Form("USUARIO")
	SE = Request.Form("SENHA")
	
	US = Replace(US,"'","''")
	US = Replace(US," ","")
	SE = Replace(SE,"'","''")
	SE = Replace(SE," ","")
	
	IF US = "" OR US = EMPTY OR SE = "" OR SE = EMPTY THEN
		msg = "Senha e/ou usuário inválidos!"
	Else
		Dim rs2
		Set rs2 = objConexao.execute("SELECT * FROM TB_VENDEDORES WHERE LOGIN= '"&US&"' AND SENHA = '"&SE&"' LIMIT 1")
		if not rs2.eof then		  
			Session("COD_VENDEDOR") = rs2("COD_VENDEDOR")
			rs2.Close
			Set rs2=Nothing
			FecharConexao()
			Response.Redirect("index_escolha.asp")
		else
			msg = "Senha e/ou usuário inválidos!"
		end if
		rs2.Close
		Set rs2=Nothing
		FecharConexao()	
	End If
End if	
	
%>
<html>
<head>
<title>Stillos Produ&ccedil;&otilde;es e Eventos - &Aacute;rea Administrativa</title>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1">
<script type="text/javascript" src='js/jquery-1.11.2.min.js'></script>
<script type="text/javascript" src='js/bootstrap.min.js'></script>
<link rel="stylesheet" type="text/css" href="css/bootstrap.min.css" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>

<script type="text/javascript">
$(function(){
 	$("#mymodal").on('hide.bs.modal', function(e){
 		location.reload();
  	});
 }); 
</script>
<style type="text/css">
<!--
.style2 {font-weight: bold; color: #CC0000; font-size: 10px;}
.style3 {color: #000000}
.style4 {
	font-size: 15px;
	color: #CC0000;
	font-weight: bold;
}
-->
</style>
</head>
<body>


<table border="0" align="center" cellpadding="0" cellspacing="0">
<TR>
<td>
<table border="0" cellpadding="0" cellspacing="0">
<TR>
<TD>
<a href="http://www.stillos.net" target="_blank"><img src="imagens/cabecalho.jpg" width="688" height="108" border="0" /></a>
</TD>
</TR>
</table>

<table width="100%" align="center" cellpadding="0" cellspacing="0" bgcolor="#FFFFFF">
<tr>
<td>

</td>
</tr>

<tr>

 <td valign="top">
<div id="conteudo">
  <div align="right"><br /><br /><br /><br /><br /><br /></div>

		 <div align="left">
		 <form method="post">

        <table width="45%" border="0" align="center">
        
          <tr>
            <td colspan="2"><div align="center">
                <span class="style4"><%=msg%></span></div></td>
          </tr>
          <tr>
            <td width="28%"><strong>Login:</strong></td>
            <td width="72%">
              <label>
                <input name="USUARIO" type="text" size="35" maxlength="40">
              </label>            </td>
          </tr>
          <tr>
            <td><strong>Senha:</strong></td>
            <td><input name="SENHA" type="password" size="35" maxlength="15"></td>
          </tr>
          <tr>
          <td colspan="2"><div align="center" style="padding-top:15px">
           
              <label>
              <input  type="submit" name="BOT" id="button" value="ENTRAR">
              </label>
          </div>            </td>
          </tr>
        </table>

        </form>

	
		 <p><br />
		     <span style="font-size:11px">&nbsp; IP: <%=Request.ServerVariables("remote_addr")%></span></p>
		 <p>
</div>
  </tr>
</table>
</td>
</tr>
</table>
</body>
</html>
