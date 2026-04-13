<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
If Session("COD_VENDEDOR") = Empty Then
Response.Redirect("http://stillos.net/loja")
End if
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

					<p align="center" class="style5">&nbsp;</p>
					<p align="center" class="style5">Compra Finalizada com sucesso! </p>
					<% if lcase(request.querystring("alerta_email")) = "true" or lcase(request.querystring("alerta_email")) = "verdadeiro" then %>
						<p align="center" class="style5">Um e-mail foi enviado para o formando com instruções de acesso ao painel.</p>
					<%end if%>
	  <p><br />
        <span class="style3"><a href="http://stillos.net/loja/index_escolha.asp">Deseja lan&ccedil;ar outro pedido?</a></span></p>
					  
					  
	      </p>
					<p><br />
					  <br />
      </p>
		<p align="center">
</div></td>
</tr>
</table>
</body>
</html>
