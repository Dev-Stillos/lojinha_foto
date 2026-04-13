<%
if Session("COD_VENDEDOR") = Empty then
	Response.Redirect("http://stillos.net/loja")
end if

Dim botao

Dim NUMERO_PEDIDO, ESPECIE, FORMANDO, ENTIDADE_DE_ENSINO, CURSO, ANO, SEMESTRE, ALBUM, CEP, INICIAL, FATURADO, RETIRADO, BRINDES, OBSERVACAO

ESPECIE							= Request.Form("ESPECIE")
FORMANDO 						= Request.Form("FORMANDO")
ENTIDADE_DE_ENSINO	= Request.Form("ENTIDADE_DE_ENSINO")
CURSO								= Request.Form("CURSO")
ANO									= Request.Form("ANO")
SEMESTRE						= Request.Form("SEMESTRE")
ALBUM								= Request.Form("ALBUM")
CEP 								= Request.Form("CEP")
EM_DINHEIRO 				= Request.Form("EM_DINHEIRO")
INICIAL 						= Request.Form("INICIAL")
FATURADO 						= Request.Form("FATURADO")
RETIRADO 						=	Request.Form("RETIRADO")
BRINDES							= Request.Form("BRINDES")
OBSERVACAO 					= Request.Form("OBSERVACAO")

%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
	<link type="text/css" rel="stylesheet" href="css/principal.css" />
	<title>Loja Virtual - Stillo's Produções e Eventos</title>
	<!-- #include virtual="loja/includes/scripts.asp" -->
</head>
<body>
	<table id="tb_p" align="center" cellpadding="0" cellspacing="0">
		<tr>
			<td>
				<img src="imagens/cabecalho.jpg" width="688" height="109" />
			</td>
			</tr>
				<!-- #include virtual="loja/includes/menu.asp" -->
			<tr>
				<td align="center">
					<p>
						<strong>Escolha a forma de Lan&ccedil;amento:</strong>
					</p>
					<table width="60%" border="0" cellspacing="0" cellpadding="10">
						<tr>
							<td style="border-bottom:#CCCCCC dashed 1px" align="left">
									<a href="parte1_formandos.asp" class="style1">1) Lan&ccedil;amento de pedido normal</a>
							</td>
						</tr>
						<tr>
							<td>
								<a href="parte1_formandos_extra.asp" class="style1">2) Lan&ccedil;amento de pedido extra (novo)</a>
							</td>
						</tr>
						<tr>
							<!--
                            <td>
							    <div class='aviso-amarelo'>
									<p align="center">
										<strong>Atenção todos os Representantes Comerciais</strong>
									</p>
									<p align="left">
										Aqueles que possuem materiais em aberto, pendentes de acerto com a empresa, não terão a partir de <strong>01/09/2013</strong> novos materiais liberados até acerto dos mesmos. <br />
										<br /> 
										Para acerto é necessário que sejam devolvidos a ficha de identificação do cliente, todo material fotográfico correspondente ao mesmo, e que seja preenchido adequadamente o relatório de devolução, inclusive o de considerações do cliente.
									</p>
								</div>
                            </td> 
                            -->
					</tr>
				</table>
			<p>&nbsp;</p>
			<p>&nbsp;</p>
		</td>
	</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>